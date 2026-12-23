//! What the draft tools remember about the drafts they wrote, so a draft a
//! desktop mail client replaced can be recognised and taken back.
//!
//! **A desktop client saves an edited draft by deleting it and creating a new
//! one.** Apple Mail and desktop Outlook both do it: the saved draft has a new
//! id, a new `createdDateTime` and no agent-draft marker, so `update_draft`
//! cannot reach it. Immutable ids do not help: they survive a folder move, not
//! a delete and a create.
//!
//! So every draft write leaves a [`DraftRecord`] here: the draft's id, its
//! conversation, its subject with the reply prefixes taken off, its To and Cc,
//! the agent's own text as it last wrote it, and when. [`is_successor`] is the
//! lineage rule `list_drafts`, `get_draft` and `adopt_draft` share; whether the
//! recorded draft still exists is the caller's question, because only Graph
//! can answer it.
//!
//! **Records outlive the pod when a state directory is configured**
//! (`M365_MCP_STATE_DIR`, a persistent volume): [`FileBackend`] writes one
//! JSON file there, replaced atomically on every change. Without one they are
//! in memory, like the cursor store, and a restart forgets them.

use std::collections::{BTreeMap, HashSet};
use std::fmt::Debug;
use std::io;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex, PoisonError};

use chrono::{DateTime, Duration, Utc};
use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::content_sandbox::strip_html;

/// How long a record is kept after the last write it records.
pub const RECORD_TTL_DAYS: i64 = 30;

/// How long after the agent's last write a replacement may be created and
/// still count as one.
pub const SUCCESSOR_WINDOW_HOURS: i64 = 48;

/// How much of the agent's own text a record keeps, in characters. Far above
/// any reply a person reads; it bounds the state file, not the drafts.
pub const MAX_AGENT_TEXT_CHARS: usize = 20_000;

/// Records kept per mailbox; the oldest go first.
pub const MAX_RECORDS_PER_SCOPE: usize = 500;

/// The file [`FileBackend`] keeps under the state directory.
pub const LEDGER_FILE: &str = "draft-ledger.json";

/// One draft the draft tools wrote, as they last wrote it.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DraftRecord {
    /// The draft's id as Graph returned it (immutable: every mail request
    /// asks for immutable ids).
    pub id: String,
    pub conversation_id: Option<String>,
    /// [`normalize_subject`] of the draft's subject.
    pub subject: String,
    /// To and Cc, lowercased.
    pub recipients: Vec<String>,
    /// The agent's own text as plain text, whitespace collapsed. Kept as
    /// written by the agent: adoption does not replace it with the
    /// principal's edit, so the agent can compare.
    pub agent_text: String,
    pub written_at: DateTime<Utc>,
    pub written_by: String,
    /// The draft this one was adopted from, when it was.
    #[serde(default)]
    pub predecessor_id: Option<String>,
    #[serde(default)]
    pub adopted_at: Option<DateTime<Utc>>,
}

/// Every record, by scope (`{tenant}/{mailbox}`).
pub type Snapshot = BTreeMap<String, Vec<DraftRecord>>;

/// Where records are kept between restarts.
pub trait LedgerBackend: Send + Sync + Debug {
    fn load(&self) -> io::Result<Snapshot>;
    fn save(&self, snapshot: &Snapshot) -> io::Result<()>;
}

/// Keeps nothing: records live as long as the process.
#[derive(Debug, Default)]
pub struct MemoryBackend;

impl LedgerBackend for MemoryBackend {
    fn load(&self) -> io::Result<Snapshot> {
        Ok(Snapshot::new())
    }

    fn save(&self, _snapshot: &Snapshot) -> io::Result<()> {
        Ok(())
    }
}

/// One JSON file, written to a temporary file beside it and renamed over it,
/// so a crash mid-write leaves the previous version, never half of one. The
/// file holds text the agent wrote into the principal's drafts, so it is
/// created readable by this process's user only.
#[derive(Debug)]
pub struct FileBackend {
    path: PathBuf,
}

impl FileBackend {
    pub fn in_dir(dir: &Path) -> Self {
        Self {
            path: dir.join(LEDGER_FILE),
        }
    }
}

impl LedgerBackend for FileBackend {
    fn load(&self) -> io::Result<Snapshot> {
        match std::fs::read(&self.path) {
            Ok(bytes) => serde_json::from_slice(&bytes)
                .map_err(|error| io::Error::new(io::ErrorKind::InvalidData, error)),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(Snapshot::new()),
            Err(error) => Err(error),
        }
    }

    fn save(&self, snapshot: &Snapshot) -> io::Result<()> {
        let bytes = serde_json::to_vec(snapshot).map_err(io::Error::other)?;
        let temporary = self.path.with_extension("json.tmp");
        let mut options = std::fs::OpenOptions::new();
        options.write(true).create(true).truncate(true);
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            options.mode(0o600);
        }
        {
            use std::io::Write;
            let mut file = options.open(&temporary)?;
            file.write_all(&bytes)?;
            file.sync_all()?;
        }
        std::fs::rename(&temporary, &self.path)
    }
}

#[derive(Debug)]
struct State {
    records: Snapshot,
    backend: Box<dyn LedgerBackend>,
}

/// The records, shared by every session the process serves.
#[derive(Debug, Clone)]
pub struct DraftLedger {
    state: Arc<Mutex<State>>,
}

impl Default for DraftLedger {
    fn default() -> Self {
        Self::in_memory()
    }
}

impl DraftLedger {
    pub fn in_memory() -> Self {
        Self::from_parts(Snapshot::new(), Box::new(MemoryBackend))
    }

    /// A ledger over `backend`, with what it holds. A file that cannot be
    /// read is an error for the caller to report; starting empty over it
    /// would overwrite it at the first write.
    pub fn with_backend(backend: Box<dyn LedgerBackend>) -> io::Result<Self> {
        let records = backend.load()?;
        Ok(Self::from_parts(records, backend))
    }

    fn from_parts(records: Snapshot, backend: Box<dyn LedgerBackend>) -> Self {
        Self {
            state: Arc::new(Mutex::new(State { records, backend })),
        }
    }

    // The save stays under the lock on purpose: two writes saving out of
    // order would leave the older snapshot on disk.
    #[allow(clippy::significant_drop_tightening)]
    fn with_state<T>(&self, change: impl FnOnce(&mut State) -> (T, bool)) -> T {
        let mut state = self.state.lock().unwrap_or_else(PoisonError::into_inner);
        let (answer, changed) = change(&mut state);
        if changed {
            let State { records, backend } = &*state;
            if let Err(error) = backend.save(records) {
                // The Graph write this records has happened; failing the tool
                // would invite a second one. The record is still in memory.
                tracing::warn!(error = %error, "could not save the draft ledger");
            }
        }
        answer
    }

    /// Keeps `record` for `scope`, replacing the record with the same id.
    pub fn record(&self, scope: &str, record: DraftRecord, now: DateTime<Utc>) {
        self.with_state(|state| {
            let list = state.records.entry(scope.to_owned()).or_default();
            list.retain(|kept| kept.id != record.id && !expired(kept, now));
            list.push(record);
            list.sort_by_key(|kept| kept.written_at);
            let excess = list.len().saturating_sub(MAX_RECORDS_PER_SCOPE);
            list.drain(..excess);
            ((), true)
        });
    }

    /// The unexpired records of `scope`, newest write first.
    pub fn records(&self, scope: &str, now: DateTime<Utc>) -> Vec<DraftRecord> {
        let mut records: Vec<DraftRecord> = self.with_state(|state| {
            let list = state
                .records
                .get(scope)
                .map(|list| {
                    list.iter()
                        .filter(|record| !expired(record, now))
                        .cloned()
                        .collect()
                })
                .unwrap_or_default();
            (list, false)
        });
        records.sort_by_key(|record| std::cmp::Reverse(record.written_at));
        records
    }

    pub fn find(&self, scope: &str, id: &str, now: DateTime<Utc>) -> Option<DraftRecord> {
        self.records(scope, now)
            .into_iter()
            .find(|record| record.id == id)
    }

    pub fn remove(&self, scope: &str, id: &str) {
        self.with_state(|state| {
            let changed = state.records.get_mut(scope).is_some_and(|list| {
                let before = list.len();
                list.retain(|record| record.id != id);
                list.len() != before
            });
            ((), changed)
        });
    }
}

fn expired(record: &DraftRecord, now: DateTime<Utc>) -> bool {
    now - record.written_at > Duration::days(RECORD_TTL_DAYS)
}

/// A subject with every leading reply or forward prefix taken off (`RE:`,
/// `AW:`, `WG:`, `FW:`, `FWD:`, repeated, any case), whitespace collapsed
/// and lowercased.
pub fn normalize_subject(subject: &str) -> String {
    let mut rest = subject.trim();
    loop {
        let lower = rest.to_ascii_lowercase();
        let stripped = ["re", "aw", "wg", "fw", "fwd"].iter().find_map(|prefix| {
            let after = lower.strip_prefix(prefix)?;
            let after = after.trim_start();
            after.strip_prefix(':').map(str::len)
        });
        match stripped {
            Some(tail) => rest = rest[rest.len() - tail..].trim_start(),
            None => break,
        }
    }
    rest.split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .to_lowercase()
}

/// To and Cc of a Graph message, lowercased.
pub fn recipients(message: &Value) -> Vec<String> {
    let mut found = Vec::new();
    for key in ["toRecipients", "ccRecipients"] {
        for recipient in message
            .get(key)
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
        {
            if let Some(address) = recipient
                .pointer("/emailAddress/address")
                .and_then(Value::as_str)
            {
                let address = address.trim().to_lowercase();
                if !address.is_empty() && !found.contains(&address) {
                    found.push(address);
                }
            }
        }
    }
    found
}

/// Markup reduced to text with its whitespace collapsed.
pub fn plain(content: &str, html: bool) -> String {
    let text = if html {
        strip_html(content)
    } else {
        content.to_owned()
    };
    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

/// The agent's own text of a draft it just wrote, bounded.
pub fn agent_text(reply: &str, html: bool) -> String {
    plain(reply, html)
        .chars()
        .take(MAX_AGENT_TEXT_CHARS)
        .collect()
}

/// The record a draft write leaves, from the message Graph returned.
pub fn record_for(
    message: &Value,
    agent_text: String,
    written_at: DateTime<Utc>,
    written_by: &str,
) -> Option<DraftRecord> {
    let id = message.get("id").and_then(Value::as_str)?;
    Some(DraftRecord {
        id: id.to_owned(),
        conversation_id: message
            .get("conversationId")
            .and_then(Value::as_str)
            .map(str::to_owned),
        subject: normalize_subject(
            message
                .get("subject")
                .and_then(Value::as_str)
                .unwrap_or_default(),
        ),
        recipients: recipients(message),
        agent_text,
        written_at,
        written_by: written_by.to_owned(),
        predecessor_id: None,
        adopted_at: None,
    })
}

fn words(text: &str) -> Vec<String> {
    text.split(|character: char| !character.is_alphanumeric())
        .filter(|word| !word.is_empty())
        .map(str::to_lowercase)
        .collect()
}

/// Runs of three words, or single words when there are fewer than three.
fn shingles(words: &[String]) -> HashSet<String> {
    if words.len() < 3 {
        return words.iter().cloned().collect();
    }
    words.windows(3).map(|window| window.join(" ")).collect()
}

/// Whether at least half of `agent` is still in `candidate`, counted in runs
/// of three words so reordering and re-wrapping do not matter and a few
/// common words do not count as the text.
pub fn keeps_half_of(agent: &str, candidate: &str) -> bool {
    let agent = shingles(&words(agent));
    if agent.is_empty() {
        return false;
    }
    let candidate = shingles(&words(candidate));
    let kept = agent
        .iter()
        .filter(|shingle| candidate.contains(*shingle))
        .count();
    kept * 2 >= agent.len()
}

/// Why a draft is not the successor of a record, or `None` when it is, as far
/// as the message itself can say. Whether the recorded draft still exists is
/// the other half of the rule and needs Graph.
pub fn not_successor(record: &DraftRecord, message: &Value) -> Option<&'static str> {
    if message.get("isDraft").and_then(Value::as_bool) != Some(true) {
        return Some("it is not a draft");
    }
    if !crate::drafts::agent_draft(message).is_null() {
        return Some("it already carries the agent-draft marker");
    }
    if message.get("id").and_then(Value::as_str) == Some(record.id.as_str()) {
        return Some("it is the recorded draft itself");
    }
    let Some(created) = message
        .get("createdDateTime")
        .and_then(Value::as_str)
        .and_then(|raw| DateTime::parse_from_rfc3339(raw).ok())
        .map(|at| at.with_timezone(&Utc))
    else {
        return Some("Graph gave no creation time for it");
    };
    if created <= record.written_at {
        return Some("it was created before the agent last wrote the recorded draft");
    }
    if created - record.written_at > Duration::hours(SUCCESSOR_WINDOW_HOURS) {
        return Some("it was created more than 48 hours after the agent last wrote");
    }
    let subject = normalize_subject(
        message
            .get("subject")
            .and_then(Value::as_str)
            .unwrap_or_default(),
    );
    if subject != record.subject {
        return Some("its subject differs");
    }
    let overlap = recipients(message)
        .iter()
        .any(|address| record.recipients.contains(address));
    if overlap {
        return None;
    }
    if message.get("body").is_none() {
        return Some(NEEDS_BODY);
    }
    let text = plain(
        crate::drafts::body_content(message),
        crate::drafts::body_is_html(message),
    );
    if !keeps_half_of(&record.agent_text, &text) {
        return Some("it shares no recipient and keeps less than half of the agent's text");
    }
    None
}

/// What [`not_successor`] answers when everything but the text test passed
/// and the message was read without its body: read it with the body and ask
/// again.
pub const NEEDS_BODY: &str = "its body was not read";

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used, clippy::panic)]
mod tests {
    use super::*;
    use serde_json::json;

    fn at(raw: &str) -> DateTime<Utc> {
        DateTime::parse_from_rfc3339(raw)
            .unwrap()
            .with_timezone(&Utc)
    }

    fn record() -> DraftRecord {
        DraftRecord {
            id: "old".to_owned(),
            conversation_id: Some("c1".to_owned()),
            subject: normalize_subject("Introducing Sam Morgan"),
            recipients: vec!["sam@example.com".to_owned()],
            agent_text: "Dear Sam, let me introduce you to Nat, who runs the lane two \
                         pilot and would like your view on the proposal."
                .to_owned(),
            written_at: at("2026-11-25T03:43:11Z"),
            written_by: "lena.example@example.net".to_owned(),
            predecessor_id: None,
            adopted_at: None,
        }
    }

    fn successor(created: &str, subject: &str, to: &str, body: &str) -> Value {
        json!({
            "id": "new",
            "isDraft": true,
            "subject": subject,
            "createdDateTime": created,
            "toRecipients": [{"emailAddress": {"address": to}}],
            "body": {"contentType": "html", "content": body},
        })
    }

    #[test]
    fn reply_prefixes_come_off_repeated_and_in_any_case() {
        for subject in [
            "RE: FST Lane 2 – TSO Use Case",
            "re:AW: Fw:  FST Lane 2 – TSO  Use Case",
            "WG : RE: fst lane 2 – tso use case",
            "FST Lane 2 – TSO Use Case",
        ] {
            assert_eq!(
                normalize_subject(subject),
                "fst lane 2 – tso use case",
                "{subject}"
            );
        }
        assert_eq!(normalize_subject("Rework: plan"), "rework: plan");
    }

    #[test]
    fn half_of_the_text_counts_in_word_runs() {
        let agent = "one two three four five six seven eight";
        assert!(keeps_half_of(agent, "ONE two three four five, and more"));
        assert!(!keeps_half_of(agent, "one two three, eight"));
        assert!(keeps_half_of("Thanks", "thanks!"));
        assert!(!keeps_half_of("", "anything"));
    }

    #[test]
    fn the_lineage_rule_needs_time_subject_and_recipients_or_text() {
        let record = record();
        let good = successor(
            "2026-11-25T03:45:47Z",
            "Introducing Sam Morgan",
            "sam@example.com",
            "<div class=\"ApplePlainTextBody\">Hi</div>",
        );
        assert_eq!(not_successor(&record, &good), None);

        let mut early = good.clone();
        early["createdDateTime"] = json!("2026-11-25T03:40:00Z");
        assert!(not_successor(&record, &early).unwrap().contains("before"));

        let mut late = good.clone();
        late["createdDateTime"] = json!("2026-11-27T04:00:00Z");
        assert!(not_successor(&record, &late).unwrap().contains("48 hours"));

        let mut other = good.clone();
        other["subject"] = json!("Something else");
        assert!(not_successor(&record, &other).unwrap().contains("subject"));

        let mut stranger = good.clone();
        stranger["toRecipients"] = json!([{"emailAddress": {"address": "x@example.com"}}]);
        assert!(
            not_successor(&record, &stranger)
                .unwrap()
                .contains("no recipient")
        );
        // The same stranger draft, but holding the agent's text, is one.
        stranger["body"]["content"] = json!(format!("<div>{}</div>", record.agent_text));
        assert_eq!(not_successor(&record, &stranger), None);

        let mut marked = good;
        marked["singleValueExtendedProperties"] = json!([crate::drafts::marker_property(
            "lena.example@example.net",
            at("2026-11-25T03:46:00Z")
        )]);
        assert!(not_successor(&record, &marked).unwrap().contains("marker"));
    }

    #[test]
    fn records_expire_are_replaced_by_id_and_are_bounded() {
        let ledger = DraftLedger::in_memory();
        let now = at("2026-11-25T04:00:00Z");
        ledger.record("t/j", record(), now);
        let mut again = record();
        again.agent_text = "changed".to_owned();
        ledger.record("t/j", again, now);
        let kept = ledger.records("t/j", now);
        assert_eq!(kept.len(), 1);
        assert_eq!(kept[0].agent_text, "changed");
        assert!(ledger.records("t/other", now).is_empty(), "scoped");
        assert!(
            ledger
                .records("t/j", now + Duration::days(RECORD_TTL_DAYS + 1))
                .is_empty(),
            "expired"
        );
        for index in 0..MAX_RECORDS_PER_SCOPE + 5 {
            let mut many = record();
            many.id = format!("id{index}");
            many.written_at = now + Duration::seconds(i64::try_from(index).unwrap());
            ledger.record("t/j", many, now);
        }
        let kept = ledger.records("t/j", now);
        assert_eq!(kept.len(), MAX_RECORDS_PER_SCOPE);
        assert!(kept.iter().all(|record| record.id != "id0"), "oldest went");
        ledger.remove("t/j", &format!("id{}", MAX_RECORDS_PER_SCOPE + 4));
        assert_eq!(ledger.records("t/j", now).len(), MAX_RECORDS_PER_SCOPE - 1);
    }

    /// **A record written before a restart is there after it.**
    #[test]
    fn the_file_backend_survives_a_restart() {
        let dir = std::env::temp_dir().join(format!(
            "m365-mcp-ledger-{}-{}",
            std::process::id(),
            rand::random::<u64>()
        ));
        std::fs::create_dir_all(&dir).unwrap();
        let now = at("2026-11-25T04:00:00Z");
        let first = DraftLedger::with_backend(Box::new(FileBackend::in_dir(&dir))).unwrap();
        first.record("t/j", record(), now);
        drop(first);
        let second = DraftLedger::with_backend(Box::new(FileBackend::in_dir(&dir))).unwrap();
        assert_eq!(second.find("t/j", "old", now), Some(record()));
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            let mode = std::fs::metadata(dir.join(LEDGER_FILE))
                .unwrap()
                .permissions()
                .mode();
            assert_eq!(mode & 0o077, 0, "{mode:o}");
        }
        std::fs::write(dir.join(LEDGER_FILE), b"not json").unwrap();
        assert!(DraftLedger::with_backend(Box::new(FileBackend::in_dir(&dir))).is_err());
        let _ = std::fs::remove_dir_all(&dir);
    }
}
