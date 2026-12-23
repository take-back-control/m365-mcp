//! Server-issued continuation handles for the paging Graph tools.
//!
//! **A caller is never asked to copy Graph's `@odata.nextLink`.** It is
//! hundreds of characters long, a model passing it back can alter its
//! `$skiptoken`, and Graph answers an altered one with `400 ParsingFailed`. A
//! short random handle is what a caller copies instead, and the link stays
//! here, so the continuation reaches Graph exactly as Graph supplied it.
//!
//! A handle names one traversal: the tool, its identifiers, its window and the
//! signed-in user it was issued to. Anything else presenting it is refused
//! before Graph is asked. Handles live in memory, so a restart forgets them;
//! the refusal says to start again from the first page, which is always
//! correct because every page is re-derivable from page one.

use std::collections::{HashMap, VecDeque};
use std::sync::{Arc, Mutex, PoisonError};
use std::time::{Duration, Instant};

use rand::RngCore;

/// How long a handle stays followable: room for a slow traversal without
/// keeping links around for a day.
#[allow(unknown_lints, clippy::duration_suboptimal_units)] // `from_hours` is newer than Rust 1.93.
pub const CURSOR_TTL: Duration = Duration::from_secs(3600);

/// Upper bound on live handles across every session, so a client paging in a
/// loop cannot grow this map without limit. The oldest is dropped first.
pub const CURSOR_CAPACITY: usize = 8192;

/// Every handle starts with this, so a refusal can tell "not one of ours" from
/// "one of ours that is unknown or expired".
pub const CURSOR_PREFIX: &str = "nl_";

/// 96 random bits, hex: 24 characters a model reproduces reliably and nobody
/// guesses.
const CURSOR_RANDOM_BYTES: usize = 12;

/// What a handle continues. All four must match for it to be followed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Binding {
    pub tool: &'static str,
    /// The tool's identifiers in a fixed order, e.g. the chat id.
    pub scope: Vec<String>,
    /// `tenant/subject` of the signed-in user, when the request carries one.
    pub subject: Option<String>,
    /// The normalised window, empty for a tool that takes none.
    pub window: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Refusal {
    /// Not a handle this server issues, such as a hand-copied Graph link.
    NotAHandle,
    /// Handle-shaped, but unknown, expired, evicted, from before a restart, or
    /// issued to another user. **Another user's handle reads as unknown**, so
    /// holding one does not reveal that it is live; the log still says which.
    Unknown,
    /// The caller's own live handle, presented for another tool, scope or window.
    Mismatch,
}

struct Entry {
    link: String,
    binding: Binding,
    issued: Instant,
}

#[derive(Default)]
struct Inner {
    entries: HashMap<String, Entry>,
    /// Issue order. Every entry has the same lifetime, so the front is the next
    /// to expire, to within the instant two concurrent issues read the clock.
    order: VecDeque<String>,
}

#[derive(Clone)]
pub struct CursorStore {
    inner: Arc<Mutex<Inner>>,
    ttl: Duration,
    capacity: usize,
}

impl Default for CursorStore {
    /// The page-continuation store: [`CURSOR_TTL`] and [`CURSOR_CAPACITY`].
    fn default() -> Self {
        Self::with_lifetime(CURSOR_TTL, CURSOR_CAPACITY)
    }
}

impl std::fmt::Debug for CursorStore {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("CursorStore")
            .finish_non_exhaustive()
    }
}

impl CursorStore {
    /// A store whose handles live `ttl` and of which at most `capacity` are
    /// live at once. The drive-delta store uses this: a delta link is followed
    /// days later, not within the hour a page continuation lasts.
    pub fn with_lifetime(ttl: Duration, capacity: usize) -> Self {
        Self {
            inner: Arc::default(),
            ttl,
            capacity: capacity.max(1),
        }
    }

    /// Keeps Graph's own `link` and returns the handle a caller passes back.
    pub fn issue(&self, link: String, binding: Binding) -> String {
        self.issue_at(link, binding, Instant::now())
    }

    /// Graph's link for `handle`, if `binding` is the traversal it was issued
    /// for. Following a handle does not consume it: a retried page is the same
    /// page.
    pub fn resolve(&self, handle: &str, binding: &Binding) -> Result<String, Refusal> {
        self.resolve_at(handle, binding, Instant::now())
    }

    fn issue_at(&self, link: String, binding: Binding, now: Instant) -> String {
        let mut bytes = [0_u8; CURSOR_RANDOM_BYTES];
        rand::thread_rng().fill_bytes(&mut bytes);
        let handle = format!("{CURSOR_PREFIX}{}", hex::encode(bytes));
        let mut inner = self.inner.lock().unwrap_or_else(PoisonError::into_inner);
        inner.expire(now, self.ttl);
        while inner.entries.len() >= self.capacity {
            let Some(oldest) = inner.order.pop_front() else {
                break;
            };
            inner.entries.remove(&oldest);
        }
        inner.entries.insert(
            handle.clone(),
            Entry {
                link,
                binding,
                issued: now,
            },
        );
        inner.order.push_back(handle.clone());
        handle
    }

    fn resolve_at(&self, handle: &str, binding: &Binding, now: Instant) -> Result<String, Refusal> {
        if !is_handle_shaped(handle) {
            return Err(Refusal::NotAHandle);
        }
        let found = {
            let mut inner = self.inner.lock().unwrap_or_else(PoisonError::into_inner);
            inner.expire(now, self.ttl);
            inner.entries.get(handle).map(|entry| {
                let owner = entry.binding.subject == binding.subject;
                (owner, entry.binding == *binding, entry.link.clone())
            })
        };
        match found {
            None => Err(Refusal::Unknown),
            Some((false, _, _)) => {
                tracing::warn!("a next_link issued to another user was presented");
                Err(Refusal::Unknown)
            }
            Some((true, false, _)) => Err(Refusal::Mismatch),
            Some((true, true, link)) => Ok(link),
        }
    }
}

impl Inner {
    fn expire(&mut self, now: Instant, ttl: Duration) {
        while let Some(oldest) = self.order.front() {
            let expired = self
                .entries
                .get(oldest)
                .is_none_or(|entry| now.saturating_duration_since(entry.issued) >= ttl);
            if !expired {
                break;
            }
            if let Some(oldest) = self.order.pop_front() {
                self.entries.remove(&oldest);
            }
        }
    }
}

fn is_handle_shaped(raw: &str) -> bool {
    raw.strip_prefix(CURSOR_PREFIX).is_some_and(|random| {
        random.len() == CURSOR_RANDOM_BYTES * 2
            && random
                .bytes()
                .all(|byte| byte.is_ascii_digit() || (b'a'..=b'f').contains(&byte))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn binding(chat: &str) -> Binding {
        Binding {
            tool: "list_chat_messages",
            scope: vec![chat.to_owned()],
            subject: Some("tenant/alice".to_owned()),
            window: String::new(),
        }
    }

    #[test]
    fn a_handle_is_short_random_and_carries_nothing_of_the_link() {
        let store = CursorStore::default();
        let link = "https://graph.microsoft.com/v1.0/me/chats/x/messages?$skiptoken=SECRET";
        let first = store.issue(link.to_owned(), binding("x"));
        let second = store.issue(link.to_owned(), binding("x"));
        assert_eq!(first.len(), CURSOR_PREFIX.len() + 24, "{first}");
        assert!(is_handle_shaped(&first), "{first}");
        assert!(!first.contains("SECRET"));
        assert_ne!(
            first, second,
            "two issues of one link must not share a handle"
        );
        assert_eq!(store.resolve(&first, &binding("x")), Ok(link.to_owned()));
    }

    #[test]
    fn a_handle_expires_at_the_ttl_and_not_before() {
        let store = CursorStore::default();
        let start = Instant::now();
        let handle = store.issue_at("l".to_owned(), binding("x"), start);
        let just_before = start + CURSOR_TTL.saturating_sub(Duration::from_millis(1));
        assert_eq!(
            store.resolve_at(&handle, &binding("x"), just_before),
            Ok("l".to_owned())
        );
        assert_eq!(
            store.resolve_at(&handle, &binding("x"), start + CURSOR_TTL),
            Err(Refusal::Unknown)
        );
    }

    #[test]
    fn the_ttl_is_an_hour_and_not_whatever_it_drifts_to() {
        assert_eq!(CURSOR_TTL.as_secs(), 60 * 60);
    }

    #[test]
    fn the_store_is_bounded_and_drops_the_oldest_first() {
        let store = CursorStore::default();
        let now = Instant::now();
        let oldest = store.issue_at("oldest".to_owned(), binding("x"), now);
        let mut newest = String::new();
        for _ in 0..CURSOR_CAPACITY {
            newest = store.issue_at("newer".to_owned(), binding("x"), now);
        }
        let inner = store.inner.lock().unwrap_or_else(PoisonError::into_inner);
        assert_eq!(inner.entries.len(), CURSOR_CAPACITY);
        assert_eq!(inner.order.len(), CURSOR_CAPACITY);
        drop(inner);
        assert_eq!(
            store.resolve_at(&oldest, &binding("x"), now),
            Err(Refusal::Unknown)
        );
        assert_eq!(
            store.resolve_at(&newest, &binding("x"), now),
            Ok("newer".to_owned())
        );
    }

    #[test]
    fn every_field_of_the_binding_is_checked() {
        let store = CursorStore::default();
        let handle = store.issue("l".to_owned(), binding("x"));
        let mut other_tool = binding("x");
        other_tool.tool = "list_chats";
        let mut other_window = binding("x");
        other_window.window = "2026-10-01T00:00:00+00:00..".to_owned();
        for presented in [binding("y"), other_tool, other_window] {
            assert_eq!(
                store.resolve(&handle, &presented),
                Err(Refusal::Mismatch),
                "{presented:?}"
            );
        }
        // Another user is told nothing more than a stranger would be.
        let mut other_subject = binding("x");
        other_subject.subject = Some("tenant/mallory".to_owned());
        let mut no_subject = binding("x");
        no_subject.subject = None;
        for presented in [other_subject, no_subject] {
            assert_eq!(
                store.resolve(&handle, &presented),
                Err(Refusal::Unknown),
                "{presented:?}"
            );
        }
    }

    #[test]
    fn only_a_handle_shaped_string_is_looked_up() {
        let store = CursorStore::default();
        for raw in [
            "",
            "https://graph.microsoft.com/v1.0/chats?$skiptoken=x",
            "nl_",
            "nl_0123456789abcdef0123456",
            "nl_0123456789abcdef012345678",
            "nl_0123456789ABCDEF01234567",
            "NL_0123456789abcdef01234567",
        ] {
            assert_eq!(
                store.resolve(raw, &binding("x")),
                Err(Refusal::NotAHandle),
                "{raw}"
            );
        }
        assert_eq!(
            store.resolve("nl_0123456789abcdef01234567", &binding("x")),
            Err(Refusal::Unknown)
        );
    }
}
