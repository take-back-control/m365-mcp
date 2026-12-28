//! Plain text out of the documents people keep in OneDrive and SharePoint:
//! Word, Excel and PowerPoint (OOXML), OpenDocument, and PDF, so
//! `sharepoint_read_file` can hand a reader the words in a file instead of
//! its bytes.
//!
//! # Why the parsing runs in a child process
//!
//! The release profile is `panic = "abort"`, and a document parser meets
//! files written by anybody: PDF parsers in particular panic on malformed
//! input. In-process, one such file would abort the server and every session
//! on it. So the server never parses a document itself: it starts **this same
//! binary** as `m365-mcp extract-text <format>`, with an empty environment,
//! the file on stdin, and a deadline of [`TIMEOUT`], and reads the text from
//! stdout. A panic, a hang or a runaway allocation is that one file's
//! failure, reported as such.
//!
//! # Bounds
//!
//! An archive member is read up to [`MAX_MEMBER_BYTES`] decompressed, so a
//! zip bomb stops there, and the text is cut at [`MAX_TEXT_BYTES`] with
//! `truncated` set. The caller then windows the text as it does a text file.
//!
//! # What is and is not extracted
//!
//! Word: the body, footnotes and endnotes (no headers, footers or comments).
//! PowerPoint: each slide in presentation order, then its speaker notes.
//! Text the author marked, with a highlight colour on the run or in a shape or
//! table cell filled yellow, is wrapped in [`HIGHLIGHT_OPEN`] and
//! [`HIGHLIGHT_CLOSE`]: a deck sent "with the open points in yellow" is
//! otherwise read with its open points indistinguishable from the rest.
//! Excel: each sheet in workbook order, one row per line, cells tab-separated,
//! values as stored (a date is its serial number, a formula its last result).
//! OpenDocument: the text of `content.xml`. PDF: the text layer only, so a
//! scanned page without OCR yields nothing, and that is said, not hidden.

use std::collections::HashMap;
use std::io::{Cursor, Read};
use std::time::Duration;

use quick_xml::events::Event;

/// The argument that turns this binary into the extractor.
pub const CHILD_ARG: &str = "extract-text";

/// The most text one extraction returns, in bytes of UTF-8.
pub const MAX_TEXT_BYTES: usize = 8 * 1024 * 1024;

/// The most one archive member may decompress to.
pub const MAX_MEMBER_BYTES: u64 = 64 * 1024 * 1024;

/// The most memory (address space) one child may use for a document of `len`
/// bytes, and its share of [`MAX_CONCURRENT_EXTRACTIONS`]. A large document
/// runs alone. Either way it fits beside the server in the 512 MiB its
/// container usually has.
const fn child_budget(len: usize) -> (u64, u32) {
    if len > 1024 * 1024 {
        (416 * 1024 * 1024, 2)
    } else {
        (208 * 1024 * 1024, 1)
    }
}

/// How long one extraction may take before the child is killed.
pub const TIMEOUT: Duration = Duration::from_secs(30);

/// Exit status of a child that extracted everything.
const EXIT_COMPLETE: i32 = 0;
/// Exit status of a child whose text was cut at [`MAX_TEXT_BYTES`].
const EXIT_TRUNCATED: i32 = 3;
/// Exit status of a child that could not read the document.
const EXIT_UNREADABLE: i32 = 2;

/// Most stderr kept from a failed child: one line of reason, not a dump.
const MAX_REASON_BYTES: u64 = 512;

/// A document format this module reads.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Format {
    Docx,
    Xlsx,
    Pptx,
    OpenDocument,
    Pdf,
}

impl Format {
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Docx => "docx",
            Self::Xlsx => "xlsx",
            Self::Pptx => "pptx",
            Self::OpenDocument => "odf",
            Self::Pdf => "pdf",
        }
    }

    pub fn parse(raw: &str) -> Option<Self> {
        [
            Self::Docx,
            Self::Xlsx,
            Self::Pptx,
            Self::OpenDocument,
            Self::Pdf,
        ]
        .into_iter()
        .find(|format| format.as_str() == raw)
    }

    /// The format of a file, by its name's extension first (what OneDrive
    /// itself goes by), then by the MIME type Graph reports. Legacy binary
    /// Office files (`.doc`, `.xls`, `.ppt`) are not read.
    pub fn detect(name: &str, mime: &str) -> Option<Self> {
        let extension = name
            .rsplit_once('.')
            .map(|(_, extension)| extension.to_ascii_lowercase());
        let by_name = match extension.as_deref() {
            Some("docx" | "docm" | "dotx" | "dotm") => Some(Self::Docx),
            Some("xlsx" | "xlsm" | "xltx" | "xltm") => Some(Self::Xlsx),
            Some("pptx" | "pptm" | "ppsx" | "ppsm" | "potx" | "potm") => Some(Self::Pptx),
            Some("odt" | "ods" | "odp" | "ott" | "ots" | "otp") => Some(Self::OpenDocument),
            Some("pdf") => Some(Self::Pdf),
            _ => None,
        };
        by_name.or_else(|| {
            let mime = mime.to_ascii_lowercase();
            if mime == "application/pdf" {
                Some(Self::Pdf)
            } else if mime
                .starts_with("application/vnd.openxmlformats-officedocument.wordprocessingml")
            {
                Some(Self::Docx)
            } else if mime
                .starts_with("application/vnd.openxmlformats-officedocument.spreadsheetml")
            {
                Some(Self::Xlsx)
            } else if mime
                .starts_with("application/vnd.openxmlformats-officedocument.presentationml")
            {
                Some(Self::Pptx)
            } else if mime.starts_with("application/vnd.oasis.opendocument.") {
                Some(Self::OpenDocument)
            } else {
                None
            }
        })
    }
}

/// The text of a document, and whether it was cut at [`MAX_TEXT_BYTES`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Extracted {
    pub text: String,
    pub truncated: bool,
}

// ---------------------------------------------------------------------------
// The parent side.
// ---------------------------------------------------------------------------

/// Extracts `bytes` as `format` in a child process (see the module docs).
/// In a test build it runs in-process, because the test binary is not the
/// server binary; `tests/extract_child.rs` drives the real child.
pub async fn extract_text(format: Format, bytes: Vec<u8>) -> Result<Extracted, String> {
    // Each extraction may use a lot of memory for a hostile file; two at once
    // bounds the total, and a third waits rather than adding to it.
    let _slot = EXTRACTIONS
        .acquire_many(child_budget(bytes.len()).1)
        .await
        .map_err(|_| "the text extractor is shutting down".to_owned())?;
    if cfg!(test) {
        return tokio::task::spawn_blocking(move || extract(format, &bytes))
            .await
            .map_err(|error| format!("the extraction task failed: {error}"))?;
    }
    let program = std::env::current_exe()
        .map_err(|error| format!("the server could not locate its own binary: {error}"))?;
    run_child(&program, &[CHILD_ARG, format.as_str()], bytes, TIMEOUT).await
}

/// Extractions running at once, across every session.
pub const MAX_CONCURRENT_EXTRACTIONS: usize = 2;
static EXTRACTIONS: std::sync::LazyLock<tokio::sync::Semaphore> =
    std::sync::LazyLock::new(|| tokio::sync::Semaphore::new(MAX_CONCURRENT_EXTRACTIONS));

/// Runs `program args…` with `input` on stdin and an empty environment, and
/// reads its stdout as the extracted text under the exit-status protocol of
/// [`child_main`]. Killed at `timeout` or when dropped.
pub async fn run_child(
    program: &std::path::Path,
    args: &[&str],
    input: Vec<u8>,
    timeout: Duration,
) -> Result<Extracted, String> {
    use tokio::io::{AsyncReadExt, AsyncWriteExt};

    let mut child = tokio::process::Command::new(program)
        .args(args)
        .env_clear()
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .kill_on_drop(true)
        .spawn()
        .map_err(|error| format!("the text extractor could not be started: {error}"))?;
    let (Some(mut stdin), Some(stdout), Some(stderr)) =
        (child.stdin.take(), child.stdout.take(), child.stderr.take())
    else {
        return Err("the text extractor was started without its pipes".to_owned());
    };
    let work = async {
        let write = async move {
            // A child that stops reading early (it failed, or needs no more)
            // closes the pipe; that is its exit status's to explain.
            let _ = stdin.write_all(&input).await;
            drop(stdin);
        };
        let read_out = async {
            let mut text = Vec::new();
            let limit = u64::try_from(MAX_TEXT_BYTES).unwrap_or(u64::MAX) + 1;
            stdout
                .take(limit)
                .read_to_end(&mut text)
                .await
                .map(|_| text)
        };
        let read_err = async {
            let mut reason = Vec::new();
            stderr
                .take(MAX_REASON_BYTES)
                .read_to_end(&mut reason)
                .await
                .map(|_| reason)
        };
        let ((), text, reason) = tokio::join!(write, read_out, read_err);
        let status = child.wait().await;
        (text, reason, status)
    };
    let Ok((text, reason, status)) = tokio::time::timeout(timeout, work).await else {
        return Err(format!(
            "reading this document's text took longer than {} seconds and was stopped",
            timeout.as_secs()
        ));
    };
    let status = status.map_err(|error| format!("the text extractor failed: {error}"))?;
    let text = text.map_err(|error| format!("the text extractor's output failed: {error}"))?;
    let reason = String::from_utf8_lossy(&reason.unwrap_or_default())
        .trim()
        .to_owned();
    match status.code() {
        Some(code @ (EXIT_COMPLETE | EXIT_TRUNCATED)) => {
            let mut text = String::from_utf8(text)
                .map_err(|_| "the text extractor returned text that is not UTF-8".to_owned())?;
            let truncated = if text.len() > MAX_TEXT_BYTES {
                cut(&mut text, MAX_TEXT_BYTES);
                true
            } else {
                code == EXIT_TRUNCATED
            };
            Ok(Extracted { text, truncated })
        }
        Some(EXIT_UNREADABLE) if !reason.is_empty() => Err(reason),
        _ => Err(
            "the document could not be parsed (the text extractor stopped abnormally, which \
             a malformed or unusual file causes, or one that needs too much memory)"
                .to_owned(),
        ),
    }
}

// ---------------------------------------------------------------------------
// The child side.
// ---------------------------------------------------------------------------

/// The extractor's entry point when this binary is started as
/// `m365-mcp extract-text <format>`: `Some(exit status)`, or `None` when it
/// was started as the server.
pub fn child_main(args: &[String]) -> Option<i32> {
    use std::io::Write;

    if args.get(1).map(String::as_str) != Some(CHILD_ARG) {
        return None;
    }
    let fail = |reason: &str| {
        let _ = writeln!(std::io::stderr(), "{reason}");
        Some(EXIT_UNREADABLE)
    };
    let Some(format) = args.get(2).and_then(|raw| Format::parse(raw)) else {
        return fail("unknown document format");
    };
    // If the pod's memory still runs out, the kernel should kill this child and
    // not the server beside it, so raise our own OOM score to the maximum.
    let _ = std::fs::write("/proc/self/oom_score_adj", "1000");
    let mut bytes = Vec::new();
    if std::io::stdin().read_to_end(&mut bytes).is_err() {
        return fail("the document could not be read from stdin");
    }
    // A few kilobytes can unfold to gigabytes, in a PDF stream or in paths
    // repeated per slide. Past the limit an allocation fails, which ends this
    // child alone. Best effort: macOS does not enforce it.
    let (memory, _) = child_budget(bytes.len());
    let _ = rlimit::setrlimit(rlimit::Resource::AS, memory, memory);
    match extract(format, &bytes) {
        Ok(extracted) => {
            let mut stdout = std::io::stdout().lock();
            if stdout.write_all(extracted.text.as_bytes()).is_err() || stdout.flush().is_err() {
                return Some(EXIT_UNREADABLE);
            }
            Some(if extracted.truncated {
                EXIT_TRUNCATED
            } else {
                EXIT_COMPLETE
            })
        }
        Err(reason) => fail(&reason),
    }
}

/// Extracts in this process. Only the child, and tests, call this directly.
pub fn extract(format: Format, bytes: &[u8]) -> Result<Extracted, String> {
    let mut sink = Sink::default();
    match format {
        Format::Pdf => pdf(bytes, &mut sink)?,
        Format::Docx => docx(&mut Archive::open(bytes)?, &mut sink)?,
        Format::Xlsx => xlsx(&mut Archive::open(bytes)?, &mut sink)?,
        Format::Pptx => pptx(&mut Archive::open(bytes)?, &mut sink)?,
        Format::OpenDocument => {
            let content = Archive::open(bytes)?
                .member("content.xml")?
                .ok_or("this OpenDocument file has no content.xml")?;
            xml_text(&content, &ODF, &mut sink)?;
        }
    }
    Ok(sink.finish())
}

/// The text so far, cut at [`MAX_TEXT_BYTES`] on a character boundary.
#[derive(Default)]
struct Sink {
    text: String,
    truncated: bool,
    /// The most bytes a spreadsheet row held before it reached the sink, so
    /// a test can see the expansion bound rather than only the output limit.
    #[cfg(test)]
    row_peak: usize,
}

impl Sink {
    fn push(&mut self, text: &str) {
        if self.truncated {
            return;
        }
        let room = MAX_TEXT_BYTES.saturating_sub(self.text.len());
        if text.len() <= room {
            self.text.push_str(text);
        } else {
            let mut end = room;
            while !text.is_char_boundary(end) {
                end -= 1;
            }
            self.text.push_str(&text[..end]);
            self.truncated = true;
        }
    }

    fn push_char(&mut self, character: char) {
        self.push(character.encode_utf8(&mut [0; 4]));
    }

    fn finish(mut self) -> Extracted {
        // Runs of blank lines are layout, not content.
        let mut text = String::with_capacity(self.text.len());
        let mut blank = 0;
        for line in self.text.lines() {
            let line = line.trim_end();
            if line.is_empty() {
                blank += 1;
                if blank > 1 {
                    continue;
                }
            } else {
                blank = 0;
            }
            text.push_str(line);
            text.push('\n');
        }
        text.trim().clone_into(&mut self.text);
        Extracted {
            text: self.text,
            truncated: self.truncated,
        }
    }
}

fn cut(text: &mut String, max: usize) {
    let mut end = max.min(text.len());
    while !text.is_char_boundary(end) {
        end -= 1;
    }
    text.truncate(end);
}

fn pdf(bytes: &[u8], sink: &mut Sink) -> Result<(), String> {
    let text = pdf_extract::extract_text_from_mem(bytes)
        .map_err(|error| format!("this PDF could not be read: {error}"))?;
    sink.push(&text);
    Ok(())
}

// ---------------------------------------------------------------------------
// Zip containers.
// ---------------------------------------------------------------------------

struct Archive<'a> {
    zip: zip::ZipArchive<Cursor<&'a [u8]>>,
}

impl<'a> Archive<'a> {
    fn open(bytes: &'a [u8]) -> Result<Self, String> {
        zip::ZipArchive::new(Cursor::new(bytes))
            .map(|zip| Self { zip })
            .map_err(|error| {
                format!(
                    "this file is not a readable Office or OpenDocument container ({error}); \
                     an encrypted or password-protected document looks like this too"
                )
            })
    }

    /// A member as text, or `None` when the archive has no such member.
    fn member(&mut self, name: &str) -> Result<Option<String>, String> {
        let file = match self.zip.by_name(name) {
            Ok(file) => file,
            Err(zip::result::ZipError::FileNotFound) => return Ok(None),
            Err(error) => return Err(format!("{name} could not be read: {error}")),
        };
        let mut bytes = Vec::new();
        file.take(MAX_MEMBER_BYTES + 1)
            .read_to_end(&mut bytes)
            .map_err(|error| format!("{name} could not be decompressed: {error}"))?;
        if u64::try_from(bytes.len()).unwrap_or(u64::MAX) > MAX_MEMBER_BYTES {
            return Err(format!(
                "{name} decompresses to more than {MAX_MEMBER_BYTES} bytes and was not read"
            ));
        }
        String::from_utf8(bytes)
            .map(Some)
            .map_err(|_| format!("{name} is not UTF-8 XML"))
    }

    /// The relationships of the part at `part` (`ppt/presentation.xml` →
    /// `ppt/_rels/presentation.xml.rels`), as id → (type, resolved path).
    fn relationships(&mut self, part: &str) -> Result<HashMap<String, (String, String)>, String> {
        let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
        let rels = if dir.is_empty() {
            format!("_rels/{file}.rels")
        } else {
            format!("{dir}/_rels/{file}.rels")
        };
        let mut map = HashMap::new();
        let Some(xml) = self.member(&rels)? else {
            return Ok(map);
        };
        for_each_element(&xml, |name, attributes| {
            if name == "Relationship"
                && let (Some(id), Some(target)) = (attributes.get("Id"), attributes.get("Target"))
            {
                let kind = attributes.get("Type").cloned().unwrap_or_default();
                map.insert(id.clone(), (kind, resolve(dir, target)));
            }
        })?;
        Ok(map)
    }
}

/// A relationship target relative to the directory of the part naming it.
fn resolve(dir: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_owned();
    }
    let mut parts: Vec<&str> = dir.split('/').filter(|part| !part.is_empty()).collect();
    for segment in target.split('/') {
        match segment {
            ".." => {
                parts.pop();
            }
            "." | "" => {}
            other => parts.push(other),
        }
    }
    parts.join("/")
}

// ---------------------------------------------------------------------------
// XML.
// ---------------------------------------------------------------------------

/// How a markup vocabulary lays out its text, by element local name.
struct Markup {
    /// Text is taken only inside these elements; empty means everywhere.
    text_in: &'static [&'static str],
    /// Subtrees ignored entirely.
    skip: &'static [&'static str],
    newline_after: &'static [&'static str],
    tab_after: &'static [&'static str],
    newline_at: &'static [&'static str],
    tab_at: &'static [&'static str],
    space_at: &'static [&'static str],
}

/// WordprocessingML. `pPr` is skipped because its tab stops are `<w:tab>`
/// too, and are not tabs in the text.
const WORD: Markup = Markup {
    text_in: &["t"],
    skip: &["pPr", "rPr"],
    newline_after: &["p", "tr"],
    tab_after: &["tc"],
    newline_at: &["br", "cr"],
    tab_at: &["tab"],
    space_at: &[],
};

/// OpenDocument `content.xml` (text, spreadsheet and presentation alike).
const ODF: Markup = Markup {
    text_in: &[],
    skip: &["annotation", "tracked-changes"],
    newline_after: &["p", "h", "list-item"],
    // Cells and rows are laid out by `OdfTable`.
    tab_after: &[],
    newline_at: &["line-break"],
    tab_at: &["tab"],
    space_at: &["s"],
};

/// OpenDocument stores a run of equal cells or rows once, with a repeat count.
struct OdfTable {
    cell_start: usize,
    cell_repeat: usize,
    row_start: usize,
    row_repeat: usize,
    /// Tabs owed before the next cell with text. Held back because a row can
    /// end in thousands of repeated empty cells.
    tabs: usize,
}

impl OdfTable {
    const fn new() -> Self {
        Self {
            cell_start: 0,
            cell_repeat: 1,
            row_start: 0,
            row_repeat: 1,
            tabs: 0,
        }
    }

    fn open(&mut self, name: &str, element: &quick_xml::events::BytesStart<'_>, sink: &Sink) {
        let repeated = |attribute: &str| {
            attributes(element)
                .iter()
                .find(|(key, _)| local(key) == attribute)
                .and_then(|(_, value)| value.parse().ok())
                .unwrap_or(1)
        };
        match name {
            "table-cell" | "covered-table-cell" => {
                self.cell_start = sink.text.len();
                self.cell_repeat = repeated("number-columns-repeated");
            }
            "table-row" => {
                self.row_start = sink.text.len();
                self.row_repeat = repeated("number-rows-repeated");
                self.tabs = 0;
            }
            _ => {}
        }
    }

    fn close(&mut self, name: &str, sink: &mut Sink) {
        if sink.truncated {
            return;
        }
        match name {
            "table-cell" | "covered-table-cell" => {
                let content = sink.text.split_off(self.cell_start);
                let content = content.trim().replace(['\t', '\n', '\r'], " ");
                if content.is_empty() {
                    self.tabs = self.tabs.saturating_add(self.cell_repeat);
                } else {
                    for _ in 0..self.cell_repeat {
                        while self.tabs > 0 && !sink.truncated {
                            sink.push_char('\t');
                            self.tabs -= 1;
                        }
                        if sink.truncated {
                            return;
                        }
                        sink.push(&content);
                        self.tabs = 1;
                    }
                }
                self.cell_start = sink.text.len();
                self.cell_repeat = 1;
            }
            "table-row" => {
                let row = sink.text[self.row_start..].to_owned();
                sink.push_char('\n');
                if !row.is_empty() {
                    for _ in 1..self.row_repeat {
                        if sink.truncated {
                            return;
                        }
                        sink.push(&row);
                        sink.push_char('\n');
                    }
                }
                self.tabs = 0;
                self.row_repeat = 1;
            }
            _ => {}
        }
    }
}

fn reader(xml: &str) -> quick_xml::Reader<&[u8]> {
    let mut reader = quick_xml::Reader::from_str(xml);
    reader.config_mut().trim_text(false);
    reader
}

fn local(name: &str) -> &str {
    name.rsplit_once(':').map_or(name, |(_, local)| local)
}

fn malformed(error: &quick_xml::Error) -> String {
    format!("the document's XML is malformed: {error}")
}

/// The text of one XML part, laid out by `markup`.
fn xml_text(xml: &str, markup: &Markup, sink: &mut Sink) -> Result<(), String> {
    let mut reader = reader(xml);
    let mut inside = 0usize;
    let mut skipping = 0usize;
    let mut table = OdfTable::new();
    let takes = |inside: usize| markup.text_in.is_empty() || inside > 0;
    loop {
        match reader.read_event().map_err(|error| malformed(&error))? {
            Event::Start(element) => {
                let name = element.name();
                let name = local(name.as_ref());
                if skipping > 0 || markup.skip.contains(&name) {
                    skipping += 1;
                    continue;
                }
                if markup.text_in.contains(&name) {
                    inside += 1;
                }
                table.open(name, &element, sink);
                layout_at(markup, name, sink);
            }
            Event::Empty(element) => {
                let name = element.name();
                let name = local(name.as_ref());
                if skipping > 0 || markup.skip.contains(&name) {
                    continue;
                }
                table.open(name, &element, sink);
                layout_at(markup, name, sink);
                layout_after(markup, name, sink);
                table.close(name, sink);
            }
            Event::End(element) => {
                if skipping > 0 {
                    skipping -= 1;
                    continue;
                }
                let name = element.name();
                let name = local(name.as_ref());
                if markup.text_in.contains(&name) {
                    inside = inside.saturating_sub(1);
                }
                layout_after(markup, name, sink);
                table.close(name, sink);
            }
            Event::Text(text) if skipping == 0 && takes(inside) => {
                let text = text.xml10_content();
                // Indentation between elements, not content.
                if !(text.contains('\n') && text.trim().is_empty()) {
                    sink.push(&text);
                }
            }
            Event::CData(text) if skipping == 0 && takes(inside) => {
                sink.push(&text.xml10_content());
            }
            Event::GeneralRef(reference) if skipping == 0 && takes(inside) => {
                push_reference(&reference, sink);
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn layout_at(markup: &Markup, name: &str, sink: &mut Sink) {
    if markup.newline_at.contains(&name) {
        sink.push_char('\n');
    } else if markup.tab_at.contains(&name) {
        sink.push_char('\t');
    } else if markup.space_at.contains(&name) {
        sink.push_char(' ');
    } else if name == "noBreakHyphen" {
        sink.push_char('-');
    }
}

fn layout_after(markup: &Markup, name: &str, sink: &mut Sink) {
    if markup.newline_after.contains(&name) {
        sink.push_char('\n');
    } else if markup.tab_after.contains(&name) {
        sink.push_char('\t');
    }
}

fn push_reference(reference: &quick_xml::events::BytesRef<'_>, sink: &mut Sink) {
    if let Ok(Some(character)) = reference.resolve_char_ref() {
        sink.push_char(character);
    } else if let Some(entity) = quick_xml::escape::resolve_predefined_entity(reference) {
        sink.push(entity);
    }
}

/// Calls `visit(local name, attributes)` for every start and empty element.
/// Attribute keys keep their prefix (`r:id`), values are unescaped.
fn for_each_element(
    xml: &str,
    mut visit: impl FnMut(&str, &HashMap<String, String>),
) -> Result<(), String> {
    let mut reader = reader(xml);
    loop {
        match reader.read_event().map_err(|error| malformed(&error))? {
            Event::Start(element) | Event::Empty(element) => {
                let attributes = attributes(&element);
                let name = element.name();
                visit(local(name.as_ref()), &attributes);
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn attributes(element: &quick_xml::events::BytesStart<'_>) -> HashMap<String, String> {
    element
        .attributes()
        .flatten()
        .filter_map(|attribute| {
            let value = attribute
                .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                .ok()?
                .into_owned();
            Some((attribute.key.as_ref().to_owned(), value))
        })
        .collect()
}

// ---------------------------------------------------------------------------
// Word, PowerPoint, Excel.
// ---------------------------------------------------------------------------

fn docx(archive: &mut Archive<'_>, sink: &mut Sink) -> Result<(), String> {
    let body = archive
        .member("word/document.xml")?
        .ok_or("this Word file has no word/document.xml")?;
    xml_text(&body, &WORD, sink)?;
    for (part, heading) in [
        ("word/footnotes.xml", "Footnotes"),
        ("word/endnotes.xml", "Endnotes"),
    ] {
        if let Some(xml) = archive.member(part)? {
            let mut notes = Sink::default();
            xml_text(&xml, &WORD, &mut notes)?;
            let notes = notes.finish().text;
            if !notes.is_empty() {
                sink.push(&format!("\n\n{heading}:\n{notes}"));
            }
        }
    }
    Ok(())
}

fn pptx(archive: &mut Archive<'_>, sink: &mut Sink) -> Result<(), String> {
    let presentation = archive
        .member("ppt/presentation.xml")?
        .ok_or("this PowerPoint file has no ppt/presentation.xml")?;
    let rels = archive.relationships("ppt/presentation.xml")?;
    let mut slides = Vec::new();
    for_each_element(&presentation, |name, attributes| {
        if name == "sldId"
            && let Some((_, path)) = attributes.get("r:id").and_then(|id| rels.get(id))
        {
            slides.push(path.clone());
        }
    })?;
    for (number, slide) in slides.iter().enumerate() {
        let Some(xml) = archive.member(slide)? else {
            continue;
        };
        sink.push(&format!("\n\nSlide {}:\n", number + 1));
        slide_text(&xml, sink)?;
        let notes = archive
            .relationships(slide)?
            .into_values()
            .find(|(kind, _)| kind.ends_with("/notesSlide"));
        if let Some((_, notes)) = notes
            && let Some(xml) = archive.member(&notes)?
        {
            let mut text = Sink::default();
            slide_text(&xml, &mut text)?;
            let text = text.finish().text;
            // A notes page repeats the slide number in a placeholder.
            if !text.is_empty() && text.parse::<u32>().is_err() {
                sink.push(&format!("\nNotes:\n{text}\n"));
            }
        }
    }
    Ok(())
}

/// Opens text the author highlighted in a slide or its notes.
pub const HIGHLIGHT_OPEN: &str = "[highlighted]";
/// Closes it, at the end of the run of highlighted text, the paragraph, or
/// the table cell.
pub const HIGHLIGHT_CLOSE: &str = "[/highlighted]";

/// Deeper than any real slide nests; a part past it is refused rather than
/// walked, so a hostile file cannot overflow the extractor's stack.
const MAX_SLIDE_DEPTH: usize = 256;

/// The most elements and pieces of text read from one slide part. Each takes
/// about 100 bytes, so a small file that decompresses to millions of empty
/// elements is refused before it takes gigabytes.
const MAX_SLIDE_NODES: usize = 500_000;

/// One element of a slide part: just enough tree to look ahead at a shape's
/// or a table cell's fill, which DrawingML writes after the cell's text.
#[derive(Default)]
struct Element {
    name: String,
    /// The `val` attribute, the only one that is read.
    val: Option<String>,
    children: Vec<Node>,
}

enum Node {
    Element(Element),
    Text(String),
}

impl Element {
    fn child(&self, name: &str) -> Option<&Self> {
        self.children.iter().find_map(|node| match node {
            Node::Element(element) if element.name == name => Some(element),
            _ => None,
        })
    }
}

fn tree(xml: &str) -> Result<Element, String> {
    let mut reader = reader(xml);
    let mut stack = vec![Element::default()];
    let element_of = |start: &quick_xml::events::BytesStart<'_>| {
        let name = start.name();
        Element {
            name: local(name.as_ref()).to_owned(),
            val: start
                .attributes()
                .flatten()
                .find(|attribute| attribute.key.as_ref() == "val")
                .and_then(|attribute| {
                    attribute
                        .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                        .ok()
                        .map(std::borrow::Cow::into_owned)
                }),
            children: Vec::new(),
        }
    };
    let push_text = |stack: &mut Vec<Element>, text: String| {
        if let Some(top) = stack.last_mut() {
            top.children.push(Node::Text(text));
        }
    };
    let mut nodes = 0usize;
    loop {
        let event = reader.read_event().map_err(|error| malformed(&error))?;
        if !matches!(event, Event::End(_)) {
            nodes += 1;
            if nodes > MAX_SLIDE_NODES {
                return Err(format!(
                    "a slide has more than {MAX_SLIDE_NODES} elements and was not read"
                ));
            }
        }
        match event {
            Event::Start(start) => {
                if stack.len() > MAX_SLIDE_DEPTH {
                    return Err("the slide nests too deeply to read".to_owned());
                }
                stack.push(element_of(&start));
            }
            Event::Empty(start) => {
                let element = element_of(&start);
                if let Some(top) = stack.last_mut() {
                    top.children.push(Node::Element(element));
                }
            }
            Event::End(_) => {
                if stack.len() > 1
                    && let Some(done) = stack.pop()
                    && let Some(parent) = stack.last_mut()
                {
                    parent.children.push(Node::Element(done));
                }
            }
            Event::Text(text) => push_text(&mut stack, text.xml10_content().into_owned()),
            Event::CData(text) => push_text(&mut stack, text.xml10_content().into_owned()),
            Event::GeneralRef(reference) => {
                let mut resolved = Sink::default();
                push_reference(&reference, &mut resolved);
                push_text(&mut stack, resolved.text);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    while stack.len() > 1 {
        if let Some(done) = stack.pop()
            && let Some(parent) = stack.last_mut()
        {
            parent.children.push(Node::Element(done));
        }
    }
    stack.pop().ok_or_else(|| "the slide is empty".to_owned())
}

/// Whether a shape's `spPr` or a cell's `tcPr` fills it yellow. Only the
/// fill counts, never an outline (`ln`, `lnL`, ...).
fn filled_yellow(properties: Option<&Element>) -> bool {
    properties
        .and_then(|properties| properties.child("solidFill"))
        .is_some_and(|fill| {
            fill.children.iter().any(|node| match node {
                Node::Element(color) => is_yellow(color),
                Node::Text(_) => false,
            })
        })
}

/// `srgbClr` in the yellow range (from pale `FFFF99` to amber `FFC000`), or
/// the preset `yellow`. Theme colours are not resolved.
fn is_yellow(color: &Element) -> bool {
    let value = color.val.as_deref();
    match (color.name.as_str(), value) {
        ("prstClr", Some(name)) => name.eq_ignore_ascii_case("yellow"),
        ("srgbClr", Some(hex)) if hex.len() == 6 => {
            let channel = |at: usize| u8::from_str_radix(&hex[at..at + 2], 16).ok();
            matches!(
                (channel(0), channel(2), channel(4)),
                (Some(red), Some(green), Some(blue))
                    if red >= 0xE0 && green >= 0xB0 && blue <= 0xB0 && red - blue >= 0x50
            )
        }
        _ => false,
    }
}

/// Text written into a [`Sink`] with highlight markers around marked runs.
struct Marked<'a> {
    sink: &'a mut Sink,
    open: bool,
}

impl Marked<'_> {
    fn text(&mut self, text: &str, highlighted: bool) {
        if highlighted && !self.open {
            self.sink.push(HIGHLIGHT_OPEN);
            self.open = true;
        } else if !highlighted && self.open && !text.trim().is_empty() {
            self.sink.push(HIGHLIGHT_CLOSE);
            self.open = false;
        }
        self.sink.push(text);
    }

    fn layout(&mut self, character: char) {
        if self.open {
            self.sink.push(HIGHLIGHT_CLOSE);
            self.open = false;
        }
        self.sink.push_char(character);
    }
}

/// DrawingML text in a PowerPoint slide or notes page: text in `t` only, a
/// newline after each paragraph and table row and at each `br`, a tab after
/// each table cell, highlighted text marked.
fn slide_text(xml: &str, sink: &mut Sink) -> Result<(), String> {
    let root = tree(xml)?;
    let mut marked = Marked { sink, open: false };
    walk_slide(&root, false, &mut marked);
    if marked.open {
        marked.sink.push(HIGHLIGHT_CLOSE);
    }
    Ok(())
}

fn walk_slide(element: &Element, highlighted: bool, out: &mut Marked<'_>) {
    let highlighted = highlighted
        || match element.name.as_str() {
            "sp" => filled_yellow(element.child("spPr")),
            "tc" => filled_yellow(element.child("tcPr")),
            "r" | "fld" => element
                .child("rPr")
                .is_some_and(|properties| properties.child("highlight").is_some()),
            _ => false,
        };
    for node in &element.children {
        match node {
            Node::Element(child) if child.name == "t" => {
                for node in &child.children {
                    if let Node::Text(text) = node
                        && !(text.contains('\n') && text.trim().is_empty())
                    {
                        out.text(text, highlighted);
                    }
                }
            }
            Node::Element(child) if child.name == "br" => out.layout('\n'),
            Node::Element(child) => walk_slide(child, highlighted, out),
            Node::Text(_) => {}
        }
    }
    match element.name.as_str() {
        "p" | "tr" => out.layout('\n'),
        "tc" => out.layout('\t'),
        _ => {}
    }
}

fn xlsx(archive: &mut Archive<'_>, sink: &mut Sink) -> Result<(), String> {
    let workbook = archive
        .member("xl/workbook.xml")?
        .ok_or("this Excel file has no xl/workbook.xml")?;
    let rels = archive.relationships("xl/workbook.xml")?;
    let shared = match archive.member("xl/sharedStrings.xml")? {
        Some(xml) => shared_strings(&xml)?,
        None => Vec::new(),
    };
    let mut sheets = Vec::new();
    for_each_element(&workbook, |name, attributes| {
        if name == "sheet"
            && let Some((_, path)) = attributes.get("r:id").and_then(|id| rels.get(id))
        {
            let title = attributes.get("name").cloned().unwrap_or_default();
            sheets.push((title, path.clone()));
        }
    })?;
    for (title, path) in sheets {
        let Some(xml) = archive.member(&path)? else {
            continue;
        };
        sink.push(&format!("\n\nSheet: {title}\n"));
        sheet(&xml, &shared, sink)?;
        if sink.truncated {
            break;
        }
    }
    Ok(())
}

/// The shared string table: each `<si>`'s text runs, without phonetic
/// guides (`<rPh>`).
fn shared_strings(xml: &str) -> Result<Vec<String>, String> {
    let mut reader = reader(xml);
    let mut strings = Vec::new();
    let mut current = String::new();
    let mut in_t = false;
    let mut phonetic = 0usize;
    loop {
        match reader.read_event().map_err(|error| malformed(&error))? {
            Event::Start(element) => match local(element.name().as_ref()) {
                "si" => current.clear(),
                "t" => in_t = true,
                "rPh" => phonetic += 1,
                _ => {}
            },
            Event::Empty(element) if local(element.name().as_ref()) == "si" => {
                strings.push(String::new());
            }
            Event::End(element) => match local(element.name().as_ref()) {
                "si" => strings.push(std::mem::take(&mut current)),
                "t" => in_t = false,
                "rPh" => phonetic = phonetic.saturating_sub(1),
                _ => {}
            },
            Event::Text(text) if in_t && phonetic == 0 => current.push_str(&text.xml10_content()),
            Event::GeneralRef(reference) if in_t && phonetic == 0 => {
                let mut one = Sink::default();
                push_reference(&reference, &mut one);
                current.push_str(&one.text);
            }
            Event::Eof => return Ok(strings),
            _ => {}
        }
    }
}

/// One worksheet, one line per row with a value, cells tab-separated in
/// their columns.
fn sheet(xml: &str, shared: &[String], sink: &mut Sink) -> Result<(), String> {
    let mut reader = reader(xml);
    let mut row: Vec<String> = Vec::new();
    // Bytes the current row holds. A shared string is copied into every cell
    // that names it, so a 4 KB archive whose 1,024 cells all point at one
    // 1 MiB string expands to 1 GiB before the sink's limit sees a byte.
    // Cells stop being kept once the row alone could fill what the sink has
    // left; the row is then cut by the sink like any other text.
    let mut row_bytes = 0usize;
    let mut cell_type = String::new();
    let mut column = 0usize;
    let mut value = String::new();
    let mut in_value = false;
    loop {
        match reader.read_event().map_err(|error| malformed(&error))? {
            Event::Start(element) => match local(element.name().as_ref()) {
                "row" => {
                    row.clear();
                    row_bytes = 0;
                }
                "c" => {
                    let attributes = attributes(&element);
                    cell_type = attributes.get("t").cloned().unwrap_or_default();
                    column = attributes
                        .get("r")
                        .and_then(|reference| column_index(reference))
                        .unwrap_or(row.len());
                    value.clear();
                }
                "v" | "t" => in_value = true,
                _ => {}
            },
            Event::End(element) => match local(element.name().as_ref()) {
                "v" | "t" => in_value = false,
                "c" => {
                    let room = MAX_TEXT_BYTES.saturating_sub(sink.text.len());
                    if row_bytes > room {
                        continue;
                    }
                    let shown = cell_value(&cell_type, &value, shared);
                    row_bytes = row_bytes.saturating_add(shown.len());
                    #[cfg(test)]
                    {
                        sink.row_peak = sink.row_peak.max(row_bytes);
                    }
                    if !shown.is_empty() && column < 16_384 {
                        if row.len() <= column {
                            row.resize(column + 1, String::new());
                        }
                        row[column] = shown.replace(['\t', '\n', '\r'], " ");
                    }
                }
                "row" => {
                    if !row.is_empty() {
                        sink.push(&row.join("\t"));
                        sink.push_char('\n');
                    }
                    if sink.truncated {
                        return Ok(());
                    }
                }
                _ => {}
            },
            Event::Text(text) if in_value => value.push_str(&text.xml10_content()),
            Event::GeneralRef(reference) if in_value => {
                let mut one = Sink::default();
                push_reference(&reference, &mut one);
                value.push_str(&one.text);
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

fn cell_value(cell_type: &str, value: &str, shared: &[String]) -> String {
    match cell_type {
        "s" => value
            .trim()
            .parse::<usize>()
            .ok()
            .and_then(|index| shared.get(index))
            .cloned()
            .unwrap_or_default(),
        "b" => match value.trim() {
            "1" => "TRUE".to_owned(),
            "0" => "FALSE".to_owned(),
            other => other.to_owned(),
        },
        _ => value.to_owned(),
    }
}

/// `C7` → 2: the zero-based column of an A1 reference.
fn column_index(reference: &str) -> Option<usize> {
    let letters: String = reference
        .chars()
        .take_while(char::is_ascii_alphabetic)
        .collect();
    if letters.is_empty() || letters.len() > 3 {
        return None;
    }
    letters
        .bytes()
        .try_fold(0usize, |index, letter| {
            Some(index * 26 + usize::from(letter.to_ascii_uppercase() - b'A') + 1)
        })
        .map(|index| index - 1)
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]
pub mod tests {
    use std::fmt::Write as _;
    use std::io::Write;

    use super::*;

    /// A zip of `(name, text)` members, stored uncompressed.
    pub fn zip_of(members: &[(&str, &str)]) -> Vec<u8> {
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (name, text) in members {
            writer.start_file(*name, options).unwrap();
            writer.write_all(text.as_bytes()).unwrap();
        }
        writer.finish().unwrap().into_inner()
    }

    const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

    pub fn docx_of(paragraphs: &[&str]) -> Vec<u8> {
        let body = paragraphs.iter().fold(String::new(), |mut body, text| {
            let _ = write!(body, "<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
            body
        });
        zip_of(&[(
            "word/document.xml",
            &format!("<w:document {W}><w:body>{body}</w:body></w:document>"),
        )])
    }

    /// A one-page PDF whose text layer says `text`, with a correct xref.
    pub fn pdf_of(text: &str) -> Vec<u8> {
        let stream = format!("BT /F1 12 Tf 72 720 Td ({text}) Tj ET");
        let objects = [
            "<< /Type /Catalog /Pages 2 0 R >>".to_owned(),
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>".to_owned(),
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R \
             /Resources << /Font << /F1 5 0 R >> >> >>"
                .to_owned(),
            format!(
                "<< /Length {} >>\nstream\n{stream}\nendstream",
                stream.len()
            ),
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>".to_owned(),
        ];
        let mut pdf = b"%PDF-1.4\n".to_vec();
        let mut offsets = Vec::new();
        for (index, object) in objects.iter().enumerate() {
            offsets.push(pdf.len());
            pdf.extend_from_slice(format!("{} 0 obj\n{object}\nendobj\n", index + 1).as_bytes());
        }
        let xref = pdf.len();
        pdf.extend_from_slice(
            format!("xref\n0 {}\n0000000000 65535 f \n", objects.len() + 1).as_bytes(),
        );
        for offset in offsets {
            pdf.extend_from_slice(format!("{offset:010} 00000 n \n").as_bytes());
        }
        pdf.extend_from_slice(
            format!(
                "trailer\n<< /Size {} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n",
                objects.len() + 1
            )
            .as_bytes(),
        );
        pdf
    }

    fn text(format: Format, bytes: &[u8]) -> String {
        extract(format, bytes).unwrap().text
    }

    #[test]
    fn formats_are_told_by_extension_then_by_mime_type() {
        assert_eq!(Format::detect("Q3 Plan.DOCX", ""), Some(Format::Docx));
        assert_eq!(Format::detect("model.xlsm", ""), Some(Format::Xlsx));
        assert_eq!(Format::detect("deck.pptx", ""), Some(Format::Pptx));
        assert_eq!(Format::detect("notes.odt", ""), Some(Format::OpenDocument));
        assert_eq!(Format::detect("scan.pdf", ""), Some(Format::Pdf));
        assert_eq!(
            Format::detect("download", "application/pdf"),
            Some(Format::Pdf)
        );
        assert_eq!(Format::detect("old.doc", "application/msword"), None);
        assert_eq!(Format::detect("photo.jpg", "image/jpeg"), None);
        for format in [
            Format::Docx,
            Format::Xlsx,
            Format::Pptx,
            Format::OpenDocument,
            Format::Pdf,
        ] {
            assert_eq!(Format::parse(format.as_str()), Some(format));
        }
    }

    #[test]
    fn word_reads_paragraphs_tabs_breaks_and_notes_but_not_tab_stops() {
        let document = format!(
            "<w:document {W}><w:body>\
             <w:p><w:pPr><w:tabs><w:tab w:val=\"left\" w:pos=\"720\"/></w:tabs></w:pPr>\
             <w:r><w:t>Name</w:t><w:tab/><w:t xml:space=\"preserve\">Role &amp; </w:t>\
             <w:t>scope</w:t></w:r></w:p>\
             <w:p><w:r><w:t>line one</w:t><w:br/><w:t>555</w:t><w:noBreakHyphen/><w:t>1234</w:t></w:r></w:p>\
             <w:p><w:r><w:instrText>PAGE</w:instrText><w:delText>gone</w:delText></w:r></w:p>\
             </w:body></w:document>"
        );
        let notes = format!(
            "<w:footnotes {W}><w:footnote><w:p><w:r><w:t>See annex B.</w:t></w:r></w:p></w:footnote></w:footnotes>"
        );
        let bytes = zip_of(&[
            ("word/document.xml", &document),
            ("word/footnotes.xml", &notes),
        ]);
        assert_eq!(
            text(Format::Docx, &bytes),
            "Name\tRole & scope\nline one\n555-1234\n\nFootnotes:\nSee annex B."
        );
    }

    #[test]
    fn powerpoint_reads_slides_in_presentation_order_with_their_notes() {
        let p = r#"xmlns:p="p" xmlns:a="a" xmlns:r="r""#;
        let slide = |words: &str| {
            format!(
                "<p:sld {p}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>{words}</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"
            )
        };
        let rels = |entries: &str| format!("<Relationships>{entries}</Relationships>");
        let bytes = zip_of(&[
            (
                "ppt/presentation.xml",
                &format!(
                    "<p:presentation {p}><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId3\"/><p:sldId id=\"257\" r:id=\"rId2\"/></p:sldIdLst></p:presentation>"
                ),
            ),
            (
                "ppt/_rels/presentation.xml.rels",
                &rels(
                    "<Relationship Id=\"rId2\" Type=\"x/slide\" Target=\"slides/slide1.xml\"/><Relationship Id=\"rId3\" Type=\"x/slide\" Target=\"slides/slide2.xml\"/>",
                ),
            ),
            ("ppt/slides/slide1.xml", &slide("Second in order")),
            ("ppt/slides/slide2.xml", &slide("First in order")),
            (
                "ppt/slides/_rels/slide2.xml.rels",
                &rels(
                    "<Relationship Id=\"rId1\" Type=\"http://schemas/notesSlide\" Target=\"../notesSlides/notesSlide7.xml\"/>",
                ),
            ),
            (
                "ppt/notesSlides/notesSlide7.xml",
                &slide("Say the number twice"),
            ),
        ]);
        assert_eq!(
            text(Format::Pptx, &bytes),
            "Slide 1:\nFirst in order\n\nNotes:\nSay the number twice\n\nSlide 2:\nSecond in order"
        );
    }

    /// A deck sent "with the open points in yellow": a run with a highlight
    /// colour, a shape filled yellow, and a table cell filled yellow, whose
    /// fill DrawingML writes after its text. An outline in yellow and a
    /// white fill are not highlights.
    #[test]
    fn powerpoint_marks_highlighted_runs_shapes_and_cells() {
        let p = r#"xmlns:p="p" xmlns:a="a" xmlns:r="r""#;
        let fill = |hex: &str| format!("<a:solidFill><a:srgbClr val=\"{hex}\"/></a:solidFill>");
        let run = |words: &str| format!("<a:r><a:rPr lang=\"en\"/><a:t>{words}</a:t></a:r>");
        let marked = |words: &str| {
            format!(
                "<a:r><a:rPr><a:highlight><a:srgbClr val=\"FFFF00\"/></a:highlight></a:rPr><a:t>{words}</a:t></a:r>"
            )
        };
        let shape = |properties: &str, body: &str| {
            format!("<p:sp><p:spPr>{properties}</p:spPr><p:txBody>{body}</p:txBody></p:sp>")
        };
        let cell = |words: &str, properties: &str| {
            format!(
                "<a:tc><a:txBody><a:p>{}</a:p></a:txBody><a:tcPr>{properties}</a:tcPr></a:tc>",
                run(words)
            )
        };
        let slide = format!(
            "<p:sld {p}><p:cSld><p:spTree>{}{}{}<p:graphicFrame><a:tbl><a:tr>{}{}</a:tr></a:tbl></p:graphicFrame></p:spTree></p:cSld></p:sld>",
            shape(
                "",
                &format!(
                    "<a:p>{}{}{}<a:br/>{}</a:p>",
                    run("Sponsor: "),
                    marked("[TSO &amp; BGs]"),
                    run(" until agreed"),
                    marked("next line")
                )
            ),
            shape(
                &fill("FFFF99"),
                &format!("<a:p>{}</a:p>", run("Funding open"))
            ),
            shape(
                &format!("{}<a:ln>{}</a:ln>", fill("FFFFFF"), fill("FFFF00")),
                &format!("<a:p>{}</a:p>", run("Plain"))
            ),
            cell("Owner", ""),
            cell("TBD", &fill("FFC000")),
        );
        let bytes = zip_of(&[
            (
                "ppt/presentation.xml",
                &format!(
                    "<p:presentation {p}><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst></p:presentation>"
                ),
            ),
            (
                "ppt/_rels/presentation.xml.rels",
                "<Relationships><Relationship Id=\"rId2\" Type=\"x/slide\" Target=\"slides/slide1.xml\"/></Relationships>",
            ),
            ("ppt/slides/slide1.xml", &slide),
        ]);
        assert_eq!(
            text(Format::Pptx, &bytes),
            "Slide 1:\nSponsor: [highlighted][TSO & BGs][/highlighted] until agreed\n\
             [highlighted]next line[/highlighted]\n\
             [highlighted]Funding open[/highlighted]\n\
             Plain\n\
             Owner\n\t[highlighted]TBD[/highlighted]",
            "a cell's paragraph ends in a newline before its tab, as before this change"
        );
    }

    /// A small file whose slide decompresses to millions of empty elements is
    /// refused before a tree of them is built.
    #[test]
    fn a_slide_with_too_many_elements_is_refused() {
        let slide = |count: usize| format!("<s>{}</s>", "<a/>".repeat(count));
        let error = slide_text(&slide(MAX_SLIDE_NODES), &mut Sink::default()).unwrap_err();
        assert!(error.contains("elements"), "{error}");
        slide_text(&slide(1000), &mut Sink::default()).unwrap();
    }

    #[test]
    fn excel_reads_sheets_in_workbook_order_with_shared_strings_in_their_columns() {
        let bytes = zip_of(&[
            (
                "xl/workbook.xml",
                r#"<workbook xmlns:r="r"><sheets><sheet name="Budget" sheetId="1" r:id="rId1"/><sheet name="Empty" sheetId="2" r:id="rId2"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<Relationships><Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="x/worksheet" Target="/xl/worksheets/sheet2.xml"/></Relationships>"#,
            ),
            (
                "xl/sharedStrings.xml",
                "<sst><si><t>Item</t></si><si><r><t>Cost </t></r><r><t>&amp; tax</t></r><rPh><t>ignored</t></rPh></si></sst>",
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>Laptop</t></is></c><c r="B2" t="b"><v>1</v></c><c r="C2"><v>1299.5</v></c></row><row r="3"/></sheetData></worksheet>"#,
            ),
            (
                "xl/worksheets/sheet2.xml",
                "<worksheet><sheetData/></worksheet>",
            ),
        ]);
        assert_eq!(
            text(Format::Xlsx, &bytes),
            "Sheet: Budget\nItem\t\tCost & tax\nLaptop\tTRUE\t1299.5\n\nSheet: Empty"
        );
        assert_eq!(column_index("A1"), Some(0));
        assert_eq!(column_index("AA10"), Some(26));
        assert_eq!(column_index("7"), None);
    }

    /// One 1 MiB shared string named by 64 cells of one row: 64 MiB if every
    /// cell keeps its copy. The row must stop keeping cells once it could
    /// fill what the output has left, so it never holds much more than that.
    #[test]
    fn a_shared_string_repeated_across_a_row_does_not_expand_past_the_output_limit() {
        let big = "x".repeat(1024 * 1024);
        let shared = vec![big];
        let cells = (0..64).fold(String::new(), |mut cells, index| {
            let _ = write!(
                cells,
                r#"<c r="{}1" t="s"><v>0</v></c>"#,
                column_name(index)
            );
            cells
        });
        let xml =
            format!("<worksheet><sheetData><row r=\"1\">{cells}</row></sheetData></worksheet>");
        let mut sink = Sink::default();
        sheet(&xml, &shared, &mut sink).unwrap();
        assert!(sink.truncated);
        assert_eq!(sink.text.len(), MAX_TEXT_BYTES);
        assert!(
            sink.row_peak <= MAX_TEXT_BYTES + 1024 * 1024,
            "a row held {} bytes",
            sink.row_peak
        );
    }

    fn column_name(mut index: usize) -> String {
        let mut name = String::new();
        loop {
            name.insert(0, char::from(b'A' + u8::try_from(index % 26).unwrap()));
            if index < 26 {
                return name;
            }
            index = index / 26 - 1;
        }
    }

    #[test]
    fn opendocument_reads_content_xml() {
        let content = r#"<office:document-content xmlns:office="o" xmlns:text="t" xmlns:table="tb">
  <office:body><office:text>
    <text:h>Minutes</text:h>
    <text:p>Agreed<text:s/>to<text:tab/>ship.<text:line-break/>Next week.</text:p>
    <office:annotation><text:p>private remark</text:p></office:annotation>
    <table:table><table:table-row><table:table-cell><text:p>a</text:p></table:table-cell></table:table-row></table:table>
  </office:text></office:body></office:document-content>"#;
        let bytes = zip_of(&[("content.xml", content)]);
        let read = text(Format::OpenDocument, &bytes);
        assert!(
            read.starts_with("Minutes\nAgreed to\tship.\nNext week.\n"),
            "{read:?}"
        );
        assert!(!read.contains("private remark"), "{read:?}");
        assert!(read.contains('a'), "{read:?}");
    }

    #[test]
    fn a_spreadsheet_keeps_repeated_cells_and_rows_in_place() {
        let cell = |attributes: &str, text: &str| {
            format!("<table:table-cell {attributes}><text:p>{text}</text:p></table:table-cell>")
        };
        let content = format!(
            "<x xmlns:text=\"t\" xmlns:table=\"tb\">\
             <table:table-row table:number-rows-repeated=\"2\">{}{}\
             <table:table-cell table:number-columns-repeated=\"2\"/>{}\
             <table:table-cell table:number-columns-repeated=\"16000\"/></table:table-row>\
             <table:table-row table:number-rows-repeated=\"1048000\">\
             <table:table-cell table:number-columns-repeated=\"16384\"/></table:table-row>\
             <table:table-row>{}</table:table-row></x>",
            cell("", "Q1"),
            cell("table:number-columns-repeated=\"3\"", "500"),
            cell("", "end</text:p><text:p>note"),
            cell("", "last"),
        );
        let read = text(Format::OpenDocument, &zip_of(&[("content.xml", &content)]));
        let row = "Q1\t500\t500\t500\t\t\tend note\n";
        assert_eq!(read, format!("{row}{row}\nlast"));

        let endless = format!(
            "<x>{}</x>",
            cell("table:number-columns-repeated=\"99999999999\"", "a")
        );
        let read = text(Format::OpenDocument, &zip_of(&[("content.xml", &endless)]));
        assert!(read.len() <= MAX_TEXT_BYTES);
    }

    #[test]
    fn a_pdf_text_layer_is_read() {
        let read = text(Format::Pdf, &pdf_of("Example board minutes 2019"));
        assert!(read.contains("Example board minutes 2019"), "{read:?}");
    }

    #[test]
    fn garbage_is_refused_with_a_reason_not_an_empty_text() {
        for format in [
            Format::Docx,
            Format::Xlsx,
            Format::Pptx,
            Format::OpenDocument,
            Format::Pdf,
        ] {
            let error = extract(format, b"not a document at all").unwrap_err();
            assert!(!error.is_empty(), "{format:?}");
        }
        let error = extract(Format::Docx, &zip_of(&[("other.xml", "<x/>")])).unwrap_err();
        assert!(error.contains("word/document.xml"), "{error}");
    }

    #[test]
    fn text_is_cut_at_the_ceiling_on_a_character_boundary_and_flagged() {
        let mut sink = Sink::default();
        sink.push(&"é".repeat(MAX_TEXT_BYTES));
        let extracted = sink.finish();
        assert!(extracted.truncated);
        assert!(extracted.text.len() <= MAX_TEXT_BYTES);
        assert!(extracted.text.chars().all(|character| character == 'é'));
    }

    #[test]
    fn a_member_that_decompresses_past_its_ceiling_is_refused() {
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated)
            .large_file(true);
        writer.start_file("word/document.xml", options).unwrap();
        let block = vec![b' '; 1024 * 1024];
        for _ in 0..=MAX_MEMBER_BYTES / (1024 * 1024) {
            writer.write_all(&block).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        assert!(bytes.len() < 1024 * 1024, "the bomb itself is small");
        let error = extract(Format::Docx, &bytes).unwrap_err();
        assert!(error.contains("decompresses to more than"), "{error}");
    }

    #[test]
    fn relationship_targets_resolve_against_their_part() {
        assert_eq!(
            resolve("ppt/slides", "../notesSlides/n1.xml"),
            "ppt/notesSlides/n1.xml"
        );
        assert_eq!(
            resolve("xl", "worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(resolve("xl", "/xl/worksheets/s.xml"), "xl/worksheets/s.xml");
    }

    /// The parent's protocol, against stand-in children: a clean exit is
    /// text, a reasoned failure is that reason, an abnormal exit is said to
    /// be one, and a hang is killed at the deadline.
    #[tokio::test]
    async fn the_child_protocol_maps_every_exit() {
        let sh = std::path::Path::new("/bin/sh");
        let run = |script: &'static str, timeout: u64| async move {
            run_child(
                sh,
                &["-c", script],
                b"input".to_vec(),
                Duration::from_secs(timeout),
            )
            .await
        };
        assert_eq!(
            run("cat", 5).await.unwrap(),
            Extracted {
                text: "input".to_owned(),
                truncated: false
            }
        );
        assert!(run("cat; exit 3", 5).await.unwrap().truncated);
        assert_eq!(
            run("echo 'this PDF is encrypted' >&2; exit 2", 5)
                .await
                .unwrap_err(),
            "this PDF is encrypted"
        );
        assert!(
            run("kill -ABRT $$", 5)
                .await
                .unwrap_err()
                .contains("stopped abnormally")
        );
        let started = std::time::Instant::now();
        let error = run("sleep 30", 1).await.unwrap_err();
        assert!(error.contains("longer than 1 seconds"), "{error}");
        assert!(started.elapsed() < Duration::from_secs(5));
        assert_eq!(
            run("printf %s \"${HOME:-no environment}\"", 5)
                .await
                .unwrap()
                .text,
            "no environment"
        );
    }
}
