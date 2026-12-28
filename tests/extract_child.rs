//! The document text extractor as the server runs it: this crate's own
//! binary started as `m365-mcp extract-text <format>`, with an empty
//! environment, the file on stdin and the text on stdout.
//!
//! The parent's side of the protocol is tested in `src/extract.rs` against
//! stand-in children; this file proves the real child keeps it, including
//! that a document which panics the parser ends the child, not the caller.

#![allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]

use std::io::Write;
use std::process::{Command, Output, Stdio};

fn extract(format: &str, input: &[u8]) -> Output {
    let mut child = Command::new(env!("CARGO_BIN_EXE_m365-mcp"))
        .args(["extract-text", format])
        .env_clear()
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    child.stdin.take().unwrap().write_all(input).unwrap();
    child.wait_with_output().unwrap()
}

/// A one-page PDF with a correct xref; `page` is the page dictionary.
fn pdf(page: &str, content: &str) -> Vec<u8> {
    let objects = [
        "<< /Type /Catalog /Pages 2 0 R >>".to_owned(),
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>".to_owned(),
        page.to_owned(),
        format!(
            "<< /Length {} >>\nstream\n{content}\nendstream",
            content.len()
        ),
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>".to_owned(),
    ];
    let mut out = b"%PDF-1.4\n".to_vec();
    let mut offsets = Vec::new();
    for (index, object) in objects.iter().enumerate() {
        offsets.push(out.len());
        out.extend_from_slice(format!("{} 0 obj\n{object}\nendobj\n", index + 1).as_bytes());
    }
    let xref = out.len();
    out.extend_from_slice(b"xref\n0 6\n0000000000 65535 f \n");
    for offset in offsets {
        out.extend_from_slice(format!("{offset:010} 00000 n \n").as_bytes());
    }
    out.extend_from_slice(
        format!("trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n").as_bytes(),
    );
    out
}

const CONTENT: &str = "BT /F1 12 Tf 72 720 Td (Quarterly review 2019) Tj ET";

#[test]
fn the_child_writes_a_documents_text_to_stdout_and_exits_zero() {
    let page = "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R \
                /Resources << /Font << /F1 5 0 R >> >> >>";
    let output = extract("pdf", &pdf(page, CONTENT));
    assert_eq!(output.status.code(), Some(0), "{output:?}");
    assert!(
        String::from_utf8(output.stdout)
            .unwrap()
            .contains("Quarterly review 2019")
    );
}

/// This PDF (a page without a `MediaBox`) panics the PDF parser. In the server
/// that would be `panic = "abort"` taking every session down; as a child it
/// is one failed exit status the parent reports for this one file.
#[test]
fn a_document_that_panics_the_parser_ends_only_the_child() {
    let page = "<< /Type /Page /Parent 2 0 R /Contents 4 0 R \
                /Resources << /Font << /F1 5 0 R >> >> >>";
    let output = extract("pdf", &pdf(page, CONTENT));
    assert!(
        !matches!(output.status.code(), Some(0 | 3)),
        "a panic must not look like text: {output:?}"
    );
    assert!(output.stdout.is_empty());
}

/// A few kilobytes whose slides all share one long path unfold to 2 GB. The
/// child runs into its memory limit; macOS does not enforce that limit.
#[cfg(target_os = "linux")]
#[test]
fn a_document_that_needs_too_much_memory_ends_only_the_child() {
    let relations = format!(
        r#"<Relationships><Relationship Id="a" Type="t" Target="{}"/></Relationships>"#,
        "a".repeat(1 << 20)
    );
    let slides = format!("<p>{}</p>", r#"<sldId r:id="a"/>"#.repeat(2000));
    let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, text) in [
        ("ppt/_rels/presentation.xml.rels", relations),
        ("ppt/presentation.xml", slides),
    ] {
        let options = zip::write::SimpleFileOptions::default();
        writer.start_file(name, options).unwrap();
        writer.write_all(text.as_bytes()).unwrap();
    }
    let output = extract("pptx", &writer.finish().unwrap().into_inner());
    assert_eq!(output.status.code(), None, "{output:?}");
}

#[test]
fn an_unreadable_document_exits_two_with_one_line_of_reason() {
    let output = extract("docx", b"not a zip");
    assert_eq!(output.status.code(), Some(2), "{output:?}");
    let reason = String::from_utf8(output.stderr).unwrap();
    assert!(reason.contains("not a readable Office"), "{reason}");
    let output = extract("rtf", b"");
    assert_eq!(output.status.code(), Some(2), "{output:?}");
}
