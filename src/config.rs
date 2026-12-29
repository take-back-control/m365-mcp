//! Process configuration. Every setting is under the `M365_MCP_` prefix.

use std::collections::HashMap;
use std::net::SocketAddr;
use std::str::FromStr;
use std::sync::{LazyLock, Mutex};

use anyhow::{Context, Result};
use url::Url;

use crate::oauth_redirect::{self, DEFAULT_REDIRECT_URIS};
use crate::tool_access::{self, ToolAccess};

pub const SERVER_NAME: &str = "m365-mcp";
pub const DEFAULT_RESOURCE_URL: &str = "http://127.0.0.1:3000";
/// The Graph scopes an owner deployment requests.
///
/// **This list decides which sign-ins succeed, not what a token can do.** Each
/// name must be consented on the Entra app registration, or every new sign-in
/// fails. Entra then returns every consented Graph permission, requested or not.
pub const GRAPH_SCOPES: &[&str] = &[
    "User.Read",
    "Mail.Read",
    "Calendars.Read",
    "Chat.Read",
    "Team.ReadBasic.All",
    "Channel.ReadBasic.All",
];

/// The OIDC built-ins every sign-in asks for. They are not registered Graph
/// permissions, and `offline_access` yields the refresh token, so the discovery
/// documents must advertise it.
const OIDC_SCOPES: &[&str] = &["openid", "offline_access"];

/// What a **delegate-mode** deployment requests: **the union** of the
/// owner's read set and the three `.Shared` permissions.
///
/// One deployment serves both users: the principal signs in
/// and reads his own account through `/me` as before, and the delegate signs in as
/// herself and reaches the principal's mailbox and calendar under
/// `/users/{principal}/...`, which a delegated token may only do with the
/// `.Shared` permissions. Exchange's grants (Send on behalf, Read and manage,
/// calendar delegate) decide whether a call on that path succeeds. Replacing
/// the owner set instead of extending it would end every Teams read for both.
///
/// **Every name here must be consented before a delegate deployment asks for
/// it**, because one unconsented scope refuses the sign-in of everybody on the
/// endpoint, the principal included (see *Changing the requested scopes* in `docs/deployment.md`).
/// `Chat.ReadWrite`, which `send_chat_message` needs, is not requested: once
/// consented it is in the token anyway, and asking would make it a condition of
/// every sign-in.
pub const DELEGATE_GRAPH_SCOPES: &[&str] = &[
    "User.Read",
    "Mail.Read",
    "Calendars.Read",
    "Chat.Read",
    "Team.ReadBasic.All",
    "Channel.ReadBasic.All",
    "Mail.ReadWrite.Shared",
    "Mail.Send.Shared",
    "Calendars.ReadWrite.Shared",
];

/// A delegate deployment: who is acted for, and who may act.
///
/// **Both halves are required and neither has a default.** A server with a
/// principal and no actors, or actors and no principal, refuses to start
/// rather than falling back to owner mode, because the fallback is a mount
/// whose writes a caller believes go one way and do not.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Delegate {
    /// The one mailbox and calendar cross-user calls may address, lowercase.
    /// It comes from configuration and never from a tool argument.
    pub principal: String,
    /// Signed-in users permitted to act for `principal`, lowercase. Matched
    /// against the validated token's username (`upn` on a Graph token).
    pub actors: Vec<String>,
}

impl Delegate {
    /// Validates the pair against the subject allowlist the auth layer
    /// enforces. Each refusal names the variable to fix.
    pub fn new(principal: &str, actors: &[String], allowed_subjects: &[String]) -> Result<Self> {
        let principal = principal.trim().to_lowercase();
        if !crate::untrusted::is_address(&principal) {
            anyhow::bail!("{ENV_DELEGATE_FOR} must be the principal's UPN, got {principal:?}");
        }
        let actors: Vec<String> = actors.iter().map(|a| a.trim().to_lowercase()).collect();
        if actors.is_empty() {
            anyhow::bail!("{ENV_DELEGATE_FOR} is set and {ENV_DELEGATE_ACTORS} is empty");
        }
        if actors.contains(&principal) {
            anyhow::bail!(
                "{ENV_DELEGATE_ACTORS} names the principal itself; a delegate mount acts as \
                 somebody else on the principal's behalf, never as the principal"
            );
        }
        if allowed_subjects.is_empty() {
            anyhow::bail!(
                "delegate mode needs {ENV_ALLOWED_SUBJECTS}: an empty allowlist admits every \
                 tenant member to a server that writes to another user's mailbox"
            );
        }
        if let Some(missing) = actors
            .iter()
            .find(|actor| !allowed_subjects.contains(actor))
        {
            anyhow::bail!("{missing} is a delegate actor and is not in {ENV_ALLOWED_SUBJECTS}");
        }
        Ok(Self { principal, actors })
    }
}

/// The delegated Graph permission the SharePoint and OneDrive read tools need.
///
/// **Delegated, never application.** Every endpoint those tools call accepts
/// `Sites.Read.All` as a delegated permission, which reads only what the
/// signed-in user could open in a browser. `Files.Read.All` is not requested
/// because nothing needs it, and `/shares` is not called because it needs a
/// write permission (`Files.ReadWrite`) even to read.
pub const SHAREPOINT_READ_SCOPE: &str = "Sites.Read.All";

/// The one delegated Graph permission `respond_to_event` needs on the owner
/// mount, and the least privileged one Microsoft documents for `accept`,
/// `tentativelyAccept` and `decline`: there is no narrower permission that
/// answers an invitation. It is the calendar write permission, so it also
/// covers creating and changing events; what keeps this mount to answering
/// invitations is that no other calendar write tool exists on it.
///
/// Requested only when `M365_MCP_EVENT_RESPONSES=on`.
pub const EVENT_RESPONSE_SCOPE: &str = "Calendars.ReadWrite";

/// The opt-in tool families. Each is off unless its variable says `on`, and each adds its
/// own delegated scopes to every requested set only while it is on, the way
/// `M365_MCP_SHAREPOINT` does: a deployment that sets none of them asks Entra
/// for exactly what it asked for before.
///
/// **Every tool in every family reaches the signed-in user's own data**, or,
/// on a delegate mount and for a configured actor only, the principal's
/// mailbox-side data (contacts, mail tips) through the same routing the mail
/// and calendar reads use. No tool takes a user argument that reads another
/// user's data. Directory lookups (users, groups, organisation contacts,
/// profile photos) are the exception by kind, not by argument: they return
/// what every member of the tenant can already see in the directory.
// Independent switches, each read from its own variable; an enum set
// would hide which variable turned which tools on.
#[allow(clippy::struct_excessive_bools)]
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
pub struct Families {
    /// `M365_MCP_CONTACTS=on`: Outlook contacts, read and write.
    pub contacts: bool,
    /// `M365_MCP_TASKS=on`: Microsoft To Do lists and tasks, the signed-in
    /// user's own.
    pub tasks: bool,
    /// `M365_MCP_TEAMS_WRITE=on`: chats and channel posts as the signed-in
    /// user, chat members, channel settings in the user's own teams, and the
    /// member lists of the user's own teams and channels.
    pub teams_write: bool,
    /// `M365_MCP_MEETINGS=on`: online meetings the signed-in user organised
    /// or attended, their transcripts, recording metadata, attendance and AI
    /// insights, and standalone meetings created in the user's own account.
    /// Ad hoc calls are not covered.
    pub meetings: bool,
    /// `M365_MCP_DIRECTORY=on`: directory lookups, the signed-in user's own
    /// relevant people, mail tips, and the organisation's own settings.
    pub directory: bool,
    /// `M365_MCP_MAILBOX_SETTINGS=on`: the signed-in user's own automatic
    /// replies (out of office), working hours, time zone, language and
    /// formats, read and written under `/me/mailboxSettings`.
    pub mailbox_settings: bool,
    /// `M365_MCP_SCHEDULING=on`: free/busy, suggested meeting times, event
    /// attachments, occurrences, reminders and calendar changes, and the
    /// event actions snooze, dismiss, cancel and forward.
    pub scheduling: bool,
    /// `M365_MCP_ROOMS=on`: The tenant's rooms and room lists
    /// (`Place.Read.All`, which needs admin consent).
    pub rooms: bool,
    /// `M365_MCP_MAIL_TRIAGE=on`: move, mark read or unread, flag and
    /// categorise messages, Focused Inbox overrides, and mail changes.
    pub mail_triage: bool,
    /// `M365_MCP_SEARCH=on`: Microsoft Search across Teams messages, events
    /// and files, and Copilot retrieval, all with the caller's own access.
    pub search: bool,
    /// `M365_MCP_PRESENCE=on`: Teams presence, read for anybody, set for the
    /// signed-in user only.
    pub presence: bool,
    /// `M365_MCP_FILES_WRITE=on`: OneDrive and document-library writes,
    /// sharing, Excel workbooks and file conversion.
    pub files_write: bool,
    /// `M365_MCP_SHAREPOINT_WRITE=on`: SharePoint list item writes.
    pub sharepoint_write: bool,
    /// `M365_MCP_PLANNER=on`: Planner tasks assigned to the signed-in user
    /// and their plans.
    pub planner: bool,
    /// `M365_MCP_ONENOTE=on`: the signed-in user's own `OneNote` notebooks.
    pub onenote: bool,
    /// `M365_MCP_SELF_WRITES=on`: the signed-in user's own mail and calendar
    /// writes (send, drafts, replies, attachments, folders, events,
    /// calendars) on their own mailbox, on every mount; on a delegate mount
    /// this is what lets the principal, signed in, write his own mailbox.
    pub self_writes: bool,
    /// `M365_MCP_PROFILE=on`: the signed-in user's own profile, settings,
    /// licences, devices and photo.
    pub profile: bool,
}

/// Delegated scopes `M365_MCP_CONTACTS=on` adds on every mount.
pub const CONTACTS_SCOPES: &[&str] = &["Contacts.ReadWrite"];
/// What it adds on a delegate mount on top, so an actor can reach the
/// principal's contacts under `/users/{principal}/contacts`.
pub const DELEGATE_CONTACTS_SCOPES: &[&str] = &["Contacts.ReadWrite.Shared"];
/// Delegated scopes `M365_MCP_TASKS=on` adds.
pub const TASKS_SCOPES: &[&str] = &["Tasks.ReadWrite"];
/// Delegated scopes `M365_MCP_MAILBOX_SETTINGS=on` adds. There is no `.Shared`
/// form: Graph gives a delegated token no route to another user's settings.
pub const MAILBOX_SETTINGS_SCOPES: &[&str] = &["MailboxSettings.ReadWrite"];
/// Delegated scopes `M365_MCP_SCHEDULING=on` adds on an owner mount:
/// `findMeetingTimes` names `Calendars.Read.Shared`, and the event actions
/// write the signed-in user's own calendar. A delegate mount already asks for
/// `Calendars.ReadWrite.Shared`, which covers both for the principal.
pub const SCHEDULING_SCOPES: &[&str] = &["Calendars.Read.Shared", "Calendars.ReadWrite"];

/// Delegated scopes `M365_MCP_ROOMS=on` adds. Admin consent required.
pub const ROOMS_SCOPES: &[&str] = &["Place.Read.All"];

/// Delegated scopes `M365_MCP_MAIL_TRIAGE=on` adds on every mount: on a
/// delegate mount the message writes reach the principal through
/// `Mail.ReadWrite.Shared`, already asked for, and the Focused Inbox
/// overrides are the signed-in user's own, which needs `Mail.ReadWrite`.
pub const MAIL_TRIAGE_SCOPES: &[&str] = &["Mail.ReadWrite"];

/// Delegated scopes `M365_MCP_SEARCH=on` adds: Microsoft Search names
/// `ChannelMessage.Read.All` for channel messages, and Copilot retrieval
/// needs both file scopes.
pub const SEARCH_SCOPES: &[&str] = &[
    "ChannelMessage.Read.All",
    "Files.Read.All",
    "Sites.Read.All",
];

/// Delegated scopes `M365_MCP_PRESENCE=on` adds.
pub const PRESENCE_SCOPES: &[&str] = &["Presence.Read.All", "Presence.ReadWrite"];

/// Delegated scopes `M365_MCP_FILES_WRITE=on` adds.
pub const FILES_WRITE_SCOPES: &[&str] = &["Files.ReadWrite.All"];

/// Delegated scopes `M365_MCP_SHAREPOINT_WRITE=on` adds.
pub const SHAREPOINT_WRITE_SCOPES: &[&str] = &["Sites.ReadWrite.All"];

/// Delegated scopes `M365_MCP_PLANNER=on` adds.
pub const PLANNER_SCOPES: &[&str] = &["Tasks.ReadWrite", "Group.Read.All"];

/// Delegated scopes `M365_MCP_ONENOTE=on` adds.
/// `Notes.ReadWrite.All` reaches a group's or a site's notebooks, which
/// `Notes.ReadWrite` alone does not.
pub const ONENOTE_SCOPES: &[&str] = &["Notes.ReadWrite", "Notes.ReadWrite.All"];

/// Delegated scopes `M365_MCP_SELF_WRITES=on` adds: the signed-in user's own
/// mailbox and calendar, written and sent from.
pub const SELF_WRITES_SCOPES: &[&str] = &[
    "Mail.ReadWrite",
    "Mail.Send",
    "Calendars.ReadWrite",
    // A large attachment is read from the caller's OneDrive or SharePoint.
    "Files.Read.All",
];

/// Delegated scopes `M365_MCP_PROFILE=on` adds: `User.ReadWrite` writes the
/// signed-in user's own profile fields and photo.
pub const PROFILE_SCOPES: &[&str] = &["User.ReadWrite"];
/// Delegated scopes `M365_MCP_TEAMS_WRITE=on` adds.
pub const TEAMS_WRITE_SCOPES: &[&str] = &[
    "Chat.Create",
    "ChatMessage.Send",
    "ChatMember.ReadWrite",
    "ChannelMessage.Send",
    "ChannelMessage.ReadWrite",
    // The guard read before an edit or a delete: `chatMessage: get` in a
    // channel names ChannelMessage.Read.All as least privileged.
    "ChannelMessage.Read.All",
    "ChannelSettings.ReadWrite.All",
    "ChannelMember.Read.All",
    "TeamMember.Read.All",
    // Chat triage: mark read or unread, hide, pin, react.
    "Chat.ReadWrite",
];
/// Delegated scopes `M365_MCP_MEETINGS=on` adds.
pub const MEETINGS_SCOPES: &[&str] = &[
    "OnlineMeetings.ReadWrite",
    "OnlineMeetingTranscript.Read.All",
    "OnlineMeetingRecording.Read.All",
    "OnlineMeetingArtifact.Read.All",
    "OnlineMeetingAiInsight.Read.All",
    // No `CallRecordings.Read.All` / `CallTranscripts.Read.All`: they cover
    // ad hoc calls, and no tool reads one (a delegated token has no way to
    // learn an ad hoc call's id). A scope no tool uses is not requested.
];
/// Delegated scopes `M365_MCP_DIRECTORY=on` adds.
pub const DIRECTORY_SCOPES: &[&str] = &[
    "People.Read.All",
    "User.Read.All",
    "Group.Read.All",
    "GroupMember.Read.All",
    "OrgContact.Read.All",
    "Organization.Read.All",
    "ProfilePhoto.Read.All",
    "PeopleSettings.Read.All",
    "GroupSettings.Read.All",
    "MailTips.ReadBasic.Shared",
];

impl Families {
    fn from_env(delegate: bool) -> Result<Self> {
        let switch = |env: &str| parse_family(env, optional_env(env).as_deref());
        let families = Self {
            contacts: switch(ENV_CONTACTS)?,
            tasks: switch(ENV_TASKS)?,
            teams_write: switch(ENV_TEAMS_WRITE)?,
            meetings: switch(ENV_MEETINGS)?,
            directory: switch(ENV_DIRECTORY)?,
            mailbox_settings: switch(ENV_MAILBOX_SETTINGS)?,
            scheduling: switch(ENV_SCHEDULING)?,
            rooms: switch(ENV_ROOMS)?,
            mail_triage: switch(ENV_MAIL_TRIAGE)?,
            search: switch(ENV_SEARCH)?,
            presence: switch(ENV_PRESENCE)?,
            files_write: switch(ENV_FILES_WRITE)?,
            sharepoint_write: switch(ENV_SHAREPOINT_WRITE)?,
            planner: switch(ENV_PLANNER)?,
            onenote: switch(ENV_ONENOTE)?,
            self_writes: switch(ENV_SELF_WRITES)?,
            profile: switch(ENV_PROFILE)?,
        };
        let added = families.scopes(delegate);
        if !added.is_empty() {
            tracing::info!(
                families = ?families,
                scopes = %added.join(" "),
                "opt-in tool families are on; every sign-in now asks for these scopes too"
            );
        }
        Ok(families)
    }

    /// The scopes the switched-on families add, in a fixed order, for an
    /// owner mount or, with `delegate`, a delegate one.
    pub fn scopes(self, delegate: bool) -> Vec<&'static str> {
        let mut scopes = Vec::new();
        if self.contacts {
            scopes.extend_from_slice(CONTACTS_SCOPES);
            if delegate {
                scopes.extend_from_slice(DELEGATE_CONTACTS_SCOPES);
            }
        }
        for (on, set) in [
            (self.tasks, TASKS_SCOPES),
            (self.teams_write, TEAMS_WRITE_SCOPES),
            (self.meetings, MEETINGS_SCOPES),
            (self.directory, DIRECTORY_SCOPES),
            (self.mailbox_settings, MAILBOX_SETTINGS_SCOPES),
            (self.scheduling && !delegate, SCHEDULING_SCOPES),
            (self.rooms, ROOMS_SCOPES),
            (self.mail_triage, MAIL_TRIAGE_SCOPES),
            (self.search, SEARCH_SCOPES),
            (self.presence, PRESENCE_SCOPES),
            (self.files_write, FILES_WRITE_SCOPES),
            (self.sharepoint_write, SHAREPOINT_WRITE_SCOPES),
            (self.planner, PLANNER_SCOPES),
            (self.onenote, ONENOTE_SCOPES),
            (self.self_writes, SELF_WRITES_SCOPES),
            (self.profile, PROFILE_SCOPES),
        ] {
            if on {
                for scope in set {
                    // Two families may name the same scope; ask once.
                    if !scopes.contains(scope) {
                        scopes.push(scope);
                    }
                }
            }
        }
        scopes
    }

    /// Every switch off: [`Default`] as a `const`.
    #[cfg(test)]
    pub const NONE: Self = Self {
        contacts: false,
        tasks: false,
        teams_write: false,
        meetings: false,
        directory: false,
        mailbox_settings: false,
        scheduling: false,
        rooms: false,
        mail_triage: false,
        search: false,
        presence: false,
        files_write: false,
        sharepoint_write: false,
        planner: false,
        onenote: false,
        self_writes: false,
        profile: false,
    };

    /// Every switch on.
    pub const EVERY: Self = Self {
        contacts: true,
        tasks: true,
        teams_write: true,
        meetings: true,
        directory: true,
        mailbox_settings: true,
        scheduling: true,
        rooms: true,
        mail_triage: true,
        search: true,
        presence: true,
        files_write: true,
        sharepoint_write: true,
        planner: true,
        onenote: true,
        self_writes: true,
        profile: true,
    };
}

type ScopeKey = (bool, bool, bool, bool, Families);
static REQUESTED: LazyLock<Mutex<HashMap<ScopeKey, &'static [&'static str]>>> =
    LazyLock::new(Mutex::default);

/// The scope set of one configuration as a `'static` slice, built once and kept
/// for the life of the process, which uses one configuration.
///
/// Each switch adds its scopes only while it is on, so a new release changes no
/// sign-in until somebody sets a variable. `event_responses` is ignored on a
/// delegate mount, which has `Calendars.ReadWrite.Shared`.
fn scope_set(
    advertised: bool,
    delegate: Option<&Delegate>,
    sharepoint: bool,
    event_responses: bool,
    families: Families,
) -> &'static [&'static str] {
    let delegate = delegate.is_some();
    let mut cache = REQUESTED
        .lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner);
    let key = (advertised, delegate, sharepoint, event_responses, families);
    cache.entry(key).or_insert_with(|| {
        let mut scopes = Vec::new();
        if advertised {
            scopes.extend_from_slice(OIDC_SCOPES);
        }
        scopes.extend_from_slice(if delegate {
            DELEGATE_GRAPH_SCOPES
        } else {
            GRAPH_SCOPES
        });
        if event_responses && !delegate {
            scopes.push(EVENT_RESPONSE_SCOPE);
        }
        if sharepoint {
            scopes.push(SHAREPOINT_READ_SCOPE);
        }
        for scope in families.scopes(delegate) {
            if !scopes.contains(&scope) {
                scopes.push(scope);
            }
        }
        Box::leak(scopes.into_boxed_slice())
    })
}

/// The Graph scopes a deployment requests, families included.
pub fn requested_scopes(
    delegate: Option<&Delegate>,
    sharepoint: bool,
    event_responses: bool,
    families: Families,
) -> &'static [&'static str] {
    scope_set(false, delegate, sharepoint, event_responses, families)
}

/// What the discovery documents advertise, families included.
pub fn requested_advertised_scopes(
    delegate: Option<&Delegate>,
    sharepoint: bool,
    event_responses: bool,
    families: Families,
) -> &'static [&'static str] {
    scope_set(true, delegate, sharepoint, event_responses, families)
}

/// One family switch: `on`, or `off`/unset. **Anything else refuses to
/// boot**, so a typo never reads as a family nobody turned on.
fn parse_family(env: &str, raw: Option<&str>) -> Result<bool> {
    match raw.map(str::to_ascii_lowercase).as_deref() {
        None | Some("off") => Ok(false),
        Some("on") => Ok(true),
        Some(other) => anyhow::bail!("{env}={other} is not understood; use `on` or `off`"),
    }
}

/// `M365_MCP_EVENT_RESPONSES`: `on` adds the one owner-mount write tool,
/// `respond_to_event`, and [`EVENT_RESPONSE_SCOPE`] to every scope set; `off`
/// or unset leaves the owner mount read-only. **Anything else refuses to
/// boot**, so a typo never reads as a capability nobody turned on, and a value
/// like `write` never reads as more than one tool.
fn parse_event_responses(raw: Option<&str>) -> Result<bool> {
    match raw.map(str::to_ascii_lowercase).as_deref() {
        None | Some("off") => Ok(false),
        Some("on") => Ok(true),
        Some(other) => anyhow::bail!(
            "{ENV_EVENT_RESPONSES}={other} is not understood; use `on` or `off`. It adds one \
             tool, respond_to_event, and no other calendar write"
        ),
    }
}

/// `M365_MCP_SHAREPOINT`: `read` switches the SharePoint and OneDrive read
/// tools on, `off` or unset leaves them off. **Anything else refuses to
/// boot**, `write` included: writes have their own switches.
fn parse_sharepoint(raw: Option<&str>) -> Result<bool> {
    match raw.map(str::to_ascii_lowercase).as_deref() {
        None | Some("off") => Ok(false),
        Some("read") => Ok(true),
        Some(other) => anyhow::bail!(
            "{ENV_SHAREPOINT}={other} is not understood; use `read` or `off`; for writes \
             set {ENV_FILES_WRITE}=on or {ENV_SHAREPOINT_WRITE}=on"
        ),
    }
}

const ENV_SHAREPOINT: &str = "M365_MCP_SHAREPOINT";
const ENV_EVENT_RESPONSES: &str = "M365_MCP_EVENT_RESPONSES";
const ENV_CONTACTS: &str = "M365_MCP_CONTACTS";
const ENV_TASKS: &str = "M365_MCP_TASKS";
const ENV_TEAMS_WRITE: &str = "M365_MCP_TEAMS_WRITE";
const ENV_MEETINGS: &str = "M365_MCP_MEETINGS";
const ENV_DIRECTORY: &str = "M365_MCP_DIRECTORY";
const ENV_MAILBOX_SETTINGS: &str = "M365_MCP_MAILBOX_SETTINGS";
const ENV_SCHEDULING: &str = "M365_MCP_SCHEDULING";
const ENV_ROOMS: &str = "M365_MCP_ROOMS";
const ENV_MAIL_TRIAGE: &str = "M365_MCP_MAIL_TRIAGE";
const ENV_SEARCH: &str = "M365_MCP_SEARCH";
const ENV_PRESENCE: &str = "M365_MCP_PRESENCE";
const ENV_FILES_WRITE: &str = "M365_MCP_FILES_WRITE";
const ENV_SHAREPOINT_WRITE: &str = "M365_MCP_SHAREPOINT_WRITE";
const ENV_PLANNER: &str = "M365_MCP_PLANNER";
const ENV_ONENOTE: &str = "M365_MCP_ONENOTE";
const ENV_SELF_WRITES: &str = "M365_MCP_SELF_WRITES";
const ENV_PROFILE: &str = "M365_MCP_PROFILE";
pub const ENV_GUEST_TENANTS: &str = "M365_MCP_GUEST_TENANTS";
/// A writable directory on a persistent volume for the draft ledger
/// (`draft_ledger.rs`). Unset keeps the records in memory only.
pub const ENV_STATE_DIR: &str = "M365_MCP_STATE_DIR";

/// `M365_MCP_STATE_DIR`, when set: where the draft ledger is kept across
/// restarts. `None` keeps it in memory, and a restart forgets which drafts
/// the draft tools wrote.
pub fn state_dir_from_env() -> Option<std::path::PathBuf> {
    optional_env(ENV_STATE_DIR).map(std::path::PathBuf::from)
}
const ENV_DELEGATE_FOR: &str = "M365_MCP_DELEGATE_FOR";
const ENV_DELEGATE_ACTORS: &str = "M365_MCP_DELEGATE_ACTORS";
const ENV_RESOURCE_URL: &str = "M365_MCP_RESOURCE_URL";
const ENV_CLIENT_ID: &str = "M365_MCP_CLIENT_ID";
const ENV_CLIENT_SECRET: &str = "M365_MCP_CLIENT_SECRET";
const ENV_TENANT_ID: &str = "M365_MCP_TENANT_ID";
const ENV_BIND_ADDR: &str = "M365_MCP_BIND_ADDR";
const ENV_DCR_CLIENT_ID: &str = "M365_MCP_DCR_CLIENT_ID";
const ENV_ALLOWED_SUBJECTS: &str = "M365_MCP_ALLOWED_SUBJECTS";
const ENV_ALLOWED_HOSTS: &str = "M365_MCP_ALLOWED_HOSTS";
const ENV_ALLOWED_ORIGINS: &str = "M365_MCP_ALLOWED_ORIGINS";
const ENV_RATE_LIMIT_BURST: &str = "M365_MCP_RATE_LIMIT_OAUTH_BURST";
const ENV_RATE_LIMIT_REPLENISH: &str = "M365_MCP_RATE_LIMIT_OAUTH_REPLENISH_SECS";

/// What every setting of this server starts with.
const PREFIX: &str = "M365_MCP_";
pub const ENV_LOG_FORMAT: &str = "M365_MCP_LOG_FORMAT";

/// Every setting under [`PREFIX`], to find misspelled ones.
const KNOWN: &[&str] = &[
    ENV_SHAREPOINT,
    ENV_EVENT_RESPONSES,
    ENV_CONTACTS,
    ENV_TASKS,
    ENV_TEAMS_WRITE,
    ENV_MEETINGS,
    ENV_DIRECTORY,
    ENV_MAILBOX_SETTINGS,
    ENV_SCHEDULING,
    ENV_ROOMS,
    ENV_MAIL_TRIAGE,
    ENV_SEARCH,
    ENV_PRESENCE,
    ENV_FILES_WRITE,
    ENV_SHAREPOINT_WRITE,
    ENV_PLANNER,
    ENV_ONENOTE,
    ENV_SELF_WRITES,
    ENV_PROFILE,
    ENV_GUEST_TENANTS,
    ENV_STATE_DIR,
    ENV_DELEGATE_FOR,
    ENV_DELEGATE_ACTORS,
    ENV_RESOURCE_URL,
    ENV_CLIENT_ID,
    ENV_CLIENT_SECRET,
    ENV_TENANT_ID,
    ENV_BIND_ADDR,
    ENV_DCR_CLIENT_ID,
    ENV_ALLOWED_SUBJECTS,
    ENV_ALLOWED_HOSTS,
    ENV_ALLOWED_ORIGINS,
    ENV_RATE_LIMIT_BURST,
    ENV_RATE_LIMIT_REPLENISH,
    ENV_LOG_FORMAT,
    oauth_redirect::ENV_OAUTH_REDIRECT_URIS,
    tool_access::ENV_READ_ONLY,
    tool_access::ENV_TOOLS,
    tool_access::ENV_DISABLED_TOOLS,
];

/// The names of the variables under [`PREFIX`] that are no setting, sorted.
pub fn unknown_settings() -> Vec<String> {
    let mut unknown: Vec<String> = std::env::vars_os()
        .map(|(name, _)| name.to_string_lossy().into_owned())
        .filter(|name| name.starts_with(PREFIX) && !KNOWN.contains(&name.as_str()))
        .collect();
    without_service_links(PREFIX, &mut unknown);
    unknown.sort_unstable();
    unknown
}

/// Kubernetes sets `…SERVICE_HOST`, `…PORT` and more by itself where a Service
/// has the name of this server.
fn without_service_links(prefix: &str, names: &mut Vec<String>) {
    if names.contains(&format!("{prefix}SERVICE_HOST")) {
        names.retain(|name| {
            let rest = &name[prefix.len()..];
            !rest.starts_with("SERVICE_") && !rest.starts_with("PORT")
        });
    }
}

#[cfg(test)]
#[test]
fn what_kubernetes_adds_is_not_called_unknown() {
    let left = |names: &[&str]| {
        let mut names = names.iter().map(|name| format!("X_{name}")).collect();
        without_service_links("X_", &mut names);
        names
    };
    let added = ["SERVICE_HOST", "SERVICE_PORT_HTTP", "PORT", "PORT_80_TCP"];
    assert!(left(&added).is_empty());
    assert_eq!(left(&["SERVICE_HOST", "READONLY"]), ["X_READONLY"]);
    assert_eq!(left(&["PORT"]), ["X_PORT"]);
}

/// Sign-ins here are a handful a day, so a burst of 60 refilling once a second
/// is never reached by real use. Tunable without a rebuild because the right
/// number is an operational question, not a compile-time one.
pub const DEFAULT_RATE_LIMIT_BURST: u32 = 60;
pub const DEFAULT_RATE_LIMIT_REPLENISH_SECS: u64 = 1;

const DEFAULT_BROWSER_ORIGINS: &[&str] = &[
    "https://claude.ai",
    "https://www.claude.ai",
    "https://cursor.com",
    "https://www.cursor.com",
];

#[derive(Debug, Clone)]
pub struct Config {
    pub resource_url: String,
    pub mcp_resource: String,
    pub callback_url: String,
    pub client_id: Option<String>,
    client_secret: Option<String>,
    pub tenant_id: String,
    pub entra_authority: String,
    pub entra_authorize_url: String,
    pub entra_token_url: String,
    /// Entra's signing keys for the tenant. Advertised in the
    /// authorization-server metadata because that document is also served at
    /// `/.well-known/openid-configuration`, where OIDC Discovery makes
    /// `jwks_uri` mandatory: a client that validates the document as OIDC
    /// rejects it outright without this field.
    pub entra_jwks_uri: String,
    /// Graph's OIDC userinfo endpoint, advertised for the same reason.
    pub userinfo_endpoint: String,
    pub bind_addr: SocketAddr,
    pub dcr_client_id: Option<String>,
    pub oauth_redirect_uris: Vec<String>,
    /// Who may use this server, matched against a validated token's `sub`,
    /// `preferred_username`, `upn` or `email`. **Empty means unrestricted**,
    /// which is the state the boot log warns about: every member of the tenant
    /// holding a token for this application is accepted.
    ///
    /// Both forms are accepted on purpose. A `sub` is stable and opaque and
    /// nobody can write one down before a first sign-in, so an allowlist that
    /// took only subjects could not be populated at all. A UPN can be reassigned
    /// after an account is deleted, which is the cost, and it is written here
    /// rather than left for somebody to discover.
    pub allowed_subjects: Vec<String>,
    pub allowed_hosts: Vec<String>,
    pub allowed_origins: Vec<String>,
    /// Which tools are offered. See [`crate::tool_access`].
    pub tool_access: ToolAccess,
    /// Token-bucket size for the unauthenticated OAuth endpoints.
    pub oauth_rate_limit_burst: u32,
    /// How often one token returns to that bucket.
    pub oauth_rate_limit_replenish: std::time::Duration,
    /// `Some` on a delegate deployment, `None` on the owner's read-only one.
    pub delegate: Option<Delegate>,
    /// `M365_MCP_SHAREPOINT=read`: the SharePoint and OneDrive read tools, and
    /// `Sites.Read.All` in every scope set. Off by default.
    pub sharepoint: bool,
    /// `M365_MCP_EVENT_RESPONSES=on`: `respond_to_event` on the owner mount,
    /// and `Calendars.ReadWrite` in every scope set. Off by default, and
    /// refused together with delegate mode.
    pub event_responses: bool,
    /// The opt-in tool families, each with its own variable and scopes.
    pub families: Families,
    /// `M365_MCP_GUEST_TENANTS`: The tenants the signed-in user is a B2B
    /// guest in that the file and SharePoint tools may reach with a `tenant`
    /// argument. Empty means the feature is off and nothing changes.
    pub guest_tenants: Vec<GuestTenant>,
}

/// `M365_MCP_GUEST_TENANTS`, parsed, and logged when on.
fn guest_tenants_from_env(home_tenant: &str) -> Result<Vec<GuestTenant>> {
    let Some(raw) = optional_env(ENV_GUEST_TENANTS) else {
        return Ok(Vec::new());
    };
    let tenants = parse_guest_tenants(&raw, home_tenant)?;
    if !tenants.is_empty() {
        tracing::info!(
            tenants = %tenants
                .iter()
                .map(|tenant| tenant.alias.as_str())
                .collect::<Vec<_>>()
                .join(","),
            "guest tenants are on: the file and SharePoint tools take a `tenant` argument"
        );
    }
    Ok(tenants)
}

/// One guest tenant: the short name a tool call uses, and its directory id.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct GuestTenant {
    pub alias: String,
    pub id: String,
}

/// `alias=<tenant GUID>` entries, comma separated. **Any malformed entry
/// refuses to boot**: a typo must not read as a tenant nobody configured, and
/// an alias pointing at the wrong GUID is exactly the mistake worth stopping
/// at boot. Aliases are lowercase `[a-z0-9-]`, at most 32 characters; the
/// home tenant, `home`, duplicates of either half, and a non-GUID id are all
/// refused.
pub fn parse_guest_tenants(raw: &str, home_tenant: &str) -> Result<Vec<GuestTenant>> {
    let mut tenants: Vec<GuestTenant> = Vec::new();
    for entry in raw
        .split(',')
        .map(str::trim)
        .filter(|entry| !entry.is_empty())
    {
        let Some((alias, id)) = entry.split_once('=') else {
            anyhow::bail!("{ENV_GUEST_TENANTS}: `{entry}` is not alias=<tenant id>");
        };
        let alias = alias.trim();
        let id = id.trim().to_ascii_lowercase();
        if alias.is_empty()
            || alias.len() > 32
            || alias == "home"
            || !alias
                .bytes()
                .all(|byte| byte.is_ascii_lowercase() || byte.is_ascii_digit() || byte == b'-')
        {
            anyhow::bail!(
                "{ENV_GUEST_TENANTS}: alias `{alias}` must be 1-32 lowercase letters, digits or \
                 hyphens, and not `home`"
            );
        }
        if !crate::auth::looks_like_directory_id(&id) {
            anyhow::bail!("{ENV_GUEST_TENANTS}: `{id}` for `{alias}` is not a tenant GUID");
        }
        if id.eq_ignore_ascii_case(home_tenant) {
            anyhow::bail!("{ENV_GUEST_TENANTS}: `{alias}` is the home tenant");
        }
        if tenants
            .iter()
            .any(|known| known.alias == alias || known.id == id)
        {
            anyhow::bail!("{ENV_GUEST_TENANTS}: `{alias}` or its id is listed twice");
        }
        tenants.push(GuestTenant {
            alias: alias.to_owned(),
            id,
        });
    }
    Ok(tenants)
}

impl Config {
    /// Pure constructor used by tests. Optional deployment settings can be
    /// attached after construction without touching process-global env state.
    pub fn new(
        resource_url: impl Into<String>,
        tenant_id: impl Into<String>,
        bind_addr: SocketAddr,
    ) -> Result<Self> {
        let resource_url = strip_trailing_slash(resource_url.into());
        let parsed = require_http_url(&resource_url, ENV_RESOURCE_URL)?;
        if parsed.path() != "/" {
            anyhow::bail!("{ENV_RESOURCE_URL} must be an origin without a path");
        }
        let tenant_id = tenant_id.into();
        let tenant_id = validate_tenant(&tenant_id)?;
        let entra_authority = format!("https://login.microsoftonline.com/{tenant_id}/v2.0");
        let oauth_base = format!("https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0");
        let entra_jwks_uri =
            format!("https://login.microsoftonline.com/{tenant_id}/discovery/v2.0/keys");
        let resource_host = parsed
            .host_str()
            .context("M365_MCP_RESOURCE_URL must include a host")?
            .to_owned();
        let resource_origin = parsed.origin().ascii_serialization();
        let mut allowed_hosts = vec![
            resource_host,
            "localhost".to_owned(),
            "127.0.0.1".to_owned(),
            "::1".to_owned(),
        ];
        dedup(&mut allowed_hosts);
        let mut allowed_origins = vec![
            resource_origin,
            "http://localhost".to_owned(),
            "http://127.0.0.1".to_owned(),
            "http://[::1]".to_owned(),
        ];
        allowed_origins.extend(DEFAULT_BROWSER_ORIGINS.iter().map(|s| (*s).to_owned()));
        dedup(&mut allowed_origins);

        Ok(Self {
            mcp_resource: format!("{resource_url}/mcp"),
            callback_url: format!("{resource_url}/oauth/callback"),
            resource_url,
            client_id: None,
            client_secret: None,
            tenant_id,
            entra_authorize_url: format!("{oauth_base}/authorize"),
            entra_token_url: format!("{oauth_base}/token"),
            entra_authority,
            entra_jwks_uri,
            userinfo_endpoint: "https://graph.microsoft.com/oidc/userinfo".to_owned(),
            bind_addr,
            dcr_client_id: None,
            oauth_redirect_uris: DEFAULT_REDIRECT_URIS
                .iter()
                .map(|s| (*s).to_owned())
                .collect(),
            allowed_subjects: Vec::new(),
            allowed_hosts,
            allowed_origins,
            tool_access: ToolAccess::default(),
            oauth_rate_limit_burst: DEFAULT_RATE_LIMIT_BURST,
            oauth_rate_limit_replenish: std::time::Duration::from_secs(
                DEFAULT_RATE_LIMIT_REPLENISH_SECS,
            ),
            delegate: None,
            sharepoint: false,
            event_responses: false,
            families: Families::default(),
            guest_tenants: Vec::new(),
        })
    }

    pub fn from_env() -> Result<Self> {
        let resource_url =
            optional_env(ENV_RESOURCE_URL).unwrap_or_else(|| DEFAULT_RESOURCE_URL.to_owned());
        let tenant_id = tenant_id_from_env()?;
        let bind_raw = optional_env(ENV_BIND_ADDR).unwrap_or_else(|| "0.0.0.0:3000".to_owned());
        let bind_addr = SocketAddr::from_str(&bind_raw)
            .with_context(|| format!("invalid {ENV_BIND_ADDR}: {bind_raw}"))?;
        let mut cfg = Self::new(resource_url, tenant_id, bind_addr)?;

        cfg.tool_access = ToolAccess::from_env()?;
        cfg.client_id = optional_env(ENV_CLIENT_ID);
        cfg.client_secret = optional_env(ENV_CLIENT_SECRET);
        cfg.dcr_client_id = optional_env(ENV_DCR_CLIENT_ID).or_else(|| cfg.client_id.clone());
        cfg.allowed_subjects = optional_env(ENV_ALLOWED_SUBJECTS)
            .map(|raw| parse_allowed_subjects(&raw))
            .unwrap_or_default();
        if cfg.client_id.is_none() {
            tracing::warn!(
                env = ENV_CLIENT_ID,
                "no client id configured; every bearer will be refused as unbound. \
                 This is fail-closed on purpose and it is why /mcp returns 401."
            );
        }
        if cfg.allowed_subjects.is_empty() {
            tracing::warn!(
                env = ENV_ALLOWED_SUBJECTS,
                "no subject allowlist configured; every member of the tenant with a token for                  this application is accepted"
            );
        }

        cfg.sharepoint = parse_sharepoint(optional_env(ENV_SHAREPOINT).as_deref())?;
        if cfg.sharepoint {
            tracing::info!(
                scope = SHAREPOINT_READ_SCOPE,
                "SharePoint and OneDrive read tools are on; every sign-in now asks for this scope"
            );
        }

        cfg.delegate = match (
            optional_env(ENV_DELEGATE_FOR),
            optional_env(ENV_DELEGATE_ACTORS),
        ) {
            (None, None) => None,
            (Some(principal), actors) => Some(Delegate::new(
                &principal,
                &actors.map(|raw| csv(&raw)).unwrap_or_default(),
                &cfg.allowed_subjects,
            )?),
            (None, Some(_)) => {
                anyhow::bail!("{ENV_DELEGATE_ACTORS} is set and {ENV_DELEGATE_FOR} is not")
            }
        };
        cfg.event_responses = parse_event_responses(optional_env(ENV_EVENT_RESPONSES).as_deref())?;
        if cfg.event_responses && cfg.delegate.is_some() {
            anyhow::bail!(
                "{ENV_EVENT_RESPONSES}=on is for the owner mount; a delegate deployment already \
                 answers the principal's invitations with its own respond_to_event"
            );
        }
        if cfg.event_responses {
            tracing::info!(
                scope = EVENT_RESPONSE_SCOPE,
                "respond_to_event is on: the owner mount can answer invitations, and every \
                 sign-in now asks for this scope"
            );
        }
        cfg.families = Families::from_env(cfg.delegate.is_some())?;
        cfg.guest_tenants = guest_tenants_from_env(&cfg.tenant_id)?;
        if let Some(delegate) = &cfg.delegate {
            tracing::info!(
                principal = %delegate.principal,
                actors = delegate.actors.len(),
                "delegate mode: cross-user writes target the principal only"
            );
        }

        if let Some(raw) = optional_env(oauth_redirect::ENV_OAUTH_REDIRECT_URIS) {
            let extras =
                oauth_redirect::parse_allowlist(&raw, oauth_redirect::ENV_OAUTH_REDIRECT_URIS)?;
            cfg.oauth_redirect_uris = oauth_redirect::merge_allowlist(&extras)?;
        }

        if let Some(raw) = optional_env(ENV_ALLOWED_HOSTS) {
            cfg.allowed_hosts.extend(csv(&raw));
            dedup(&mut cfg.allowed_hosts);
        }
        if let Some(raw) = optional_env(ENV_ALLOWED_ORIGINS) {
            let extras = csv(&raw)
                .into_iter()
                .map(|origin| validate_origin(&origin))
                .collect::<Result<Vec<_>>>()?;
            cfg.allowed_origins.extend(extras);
            dedup(&mut cfg.allowed_origins);
        }
        if let Some(raw) = optional_env(ENV_RATE_LIMIT_BURST) {
            cfg.oauth_rate_limit_burst = raw
                .parse()
                .with_context(|| format!("invalid {ENV_RATE_LIMIT_BURST}: {raw}"))?;
        }
        if let Some(raw) = optional_env(ENV_RATE_LIMIT_REPLENISH) {
            let seconds: u64 = raw
                .parse()
                .with_context(|| format!("invalid {ENV_RATE_LIMIT_REPLENISH}: {raw}"))?;
            cfg.oauth_rate_limit_replenish = std::time::Duration::from_secs(seconds);
        }
        Ok(cfg)
    }

    /// The Graph scopes this deployment requests: the owner's read set, or the
    /// delegate's `.Shared` set.
    pub fn graph_scopes(&self) -> &'static [&'static str] {
        requested_scopes(
            self.delegate.as_ref(),
            self.sharepoint,
            self.event_responses,
            self.families,
        )
    }

    pub fn advertised_scopes(&self) -> &'static [&'static str] {
        requested_advertised_scopes(
            self.delegate.as_ref(),
            self.sharepoint,
            self.event_responses,
            self.families,
        )
    }

    pub fn client_secret(&self) -> Option<&str> {
        self.client_secret.as_deref()
    }

    #[must_use]
    #[cfg_attr(not(test), allow(dead_code))]
    pub fn with_client_id(mut self, client_id: Option<&str>) -> Self {
        self.client_id = client_id.map(str::to_owned);
        self.dcr_client_id = self.client_id.clone();
        self
    }
}

/// `M365_MCP_TENANT_ID`, required: there is no sensible default tenant, and
/// anything but the Directory (tenant) GUID is refused.
fn tenant_id_from_env() -> Result<String> {
    let tenant_id = std::env::var(ENV_TENANT_ID)
        .with_context(|| format!("{ENV_TENANT_ID} is required: the Directory (tenant) GUID"))?;
    require_directory_id(&tenant_id)?;
    Ok(tenant_id)
}

/// The deployed server binds every bearer to its home tenant by comparing
/// `tid` with this value, and that comparison only exists for a directory id:
/// a domain such as `example.net` cannot be compared with a `tid` at all. The
/// registration is multi-tenant (guest tenants), so a domain here would let a
/// genuine token from any tenant that consented through whenever the subject
/// allowlist is empty. So the process refuses to boot on anything but the
/// Directory (tenant) GUID; `Config::new` stays permissive for tests.
pub fn require_directory_id(raw: &str) -> Result<()> {
    if crate::auth::looks_like_directory_id(raw.trim()) {
        Ok(())
    } else {
        anyhow::bail!(
            "{ENV_TENANT_ID} must be the Directory (tenant) GUID from Entra, not `{}`: \
             the home-tenant check on every bearer compares it with the token's tid",
            raw.trim()
        )
    }
}

fn validate_tenant(raw: &str) -> Result<String> {
    let tenant = raw.trim();
    if tenant.is_empty()
        || !tenant
            .chars()
            .all(|character| character.is_ascii_alphanumeric() || matches!(character, '.' | '-'))
    {
        anyhow::bail!("{ENV_TENANT_ID} looks invalid: {raw}");
    }
    if ["common", "organizations", "consumers"]
        .iter()
        .any(|blocked| tenant.eq_ignore_ascii_case(blocked))
    {
        anyhow::bail!(
            "{ENV_TENANT_ID}={tenant} is a multi-tenant authority; use the Directory (tenant) ID from Entra"
        );
    }
    Ok(tenant.to_owned())
}

fn require_http_url(raw: &str, key: &str) -> Result<Url> {
    let url = Url::parse(raw).with_context(|| format!("{key} must be an absolute http(s) URL"))?;
    if !matches!(url.scheme(), "http" | "https") || url.host_str().is_none() {
        anyhow::bail!("{key} must be an absolute http(s) URL, got: {raw}");
    }
    if url.query().is_some() || url.fragment().is_some() || !url.username().is_empty() {
        anyhow::bail!("{key} must be an origin URL without userinfo, query, or fragment");
    }
    Ok(url)
}

fn validate_origin(raw: &str) -> Result<String> {
    let url = require_http_url(raw, ENV_ALLOWED_ORIGINS)?;
    if url.path() != "/" {
        anyhow::bail!("{ENV_ALLOWED_ORIGINS} entries must be origins without paths: {raw}");
    }
    Ok(url.origin().ascii_serialization())
}

/// Split on commas, trim, drop empties, case-fold once here so the hot path
/// does not fold on every request.
fn parse_allowed_subjects(raw: &str) -> Vec<String> {
    let mut out = Vec::new();
    for entry in raw.split(',') {
        let entry = entry.trim().to_lowercase();
        if !entry.is_empty() && !out.contains(&entry) {
            out.push(entry);
        }
    }
    out
}

fn optional_env(key: &str) -> Option<String> {
    std::env::var(key)
        .ok()
        .map(|s| s.trim().to_owned())
        .filter(|s| !s.is_empty())
}

fn csv(raw: &str) -> Vec<String> {
    raw.split(',')
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(str::to_owned)
        .collect()
}

fn strip_trailing_slash(mut raw: String) -> String {
    while raw.ends_with('/') {
        raw.pop();
    }
    raw
}

fn dedup(values: &mut Vec<String>) {
    let mut seen = std::collections::HashSet::new();
    values.retain(|value| seen.insert(value.clone()));
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod tests {
    use super::*;

    /// A tenant given as a domain: accepted by `Config::new`, refused by
    /// `require_directory_id` at boot.
    const DEFAULT_TENANT: &str = "example.net";

    fn config(tenant: &str) -> Result<Config> {
        Config::new(
            "https://m365-mcp.example.net/",
            tenant,
            SocketAddr::from(([0, 0, 0, 0], 3000)),
        )
    }

    #[test]
    fn a_domain_tenant_builds_the_authorize_url() {
        let cfg = config(DEFAULT_TENANT).unwrap();
        assert_eq!(cfg.tenant_id, "example.net");
        assert_eq!(
            cfg.entra_authorize_url,
            "https://login.microsoftonline.com/example.net/oauth2/v2.0/authorize"
        );
    }

    #[test]
    fn the_deployed_tenant_must_be_a_directory_id() {
        assert!(require_directory_id(DEFAULT_TENANT).is_err());
        assert!(require_directory_id("not-a-guid").is_err());
        assert!(require_directory_id("e1ead87f-d93b-4030-abb3-8b043a3eafd").is_err());
        assert!(require_directory_id("00000001-0000-4000-8000-000000000001").is_ok());
        assert!(require_directory_id(" 00000001-0000-4000-8000-000000000001 ").is_ok());
    }

    #[test]
    fn multi_tenant_authorities_fail_closed() {
        for tenant in ["common", "organizations", "consumers", "ORGANIZATIONS"] {
            assert!(config(tenant).is_err(), "{tenant}");
        }
    }

    #[test]
    fn resource_and_callback_are_derived_from_origin() {
        let cfg = config(DEFAULT_TENANT).unwrap();
        assert_eq!(cfg.resource_url, "https://m365-mcp.example.net");
        assert_eq!(cfg.mcp_resource, "https://m365-mcp.example.net/mcp");
        assert_eq!(
            cfg.callback_url,
            "https://m365-mcp.example.net/oauth/callback"
        );
    }

    fn subjects(values: &[&str]) -> Vec<String> {
        values.iter().map(|value| (*value).to_owned()).collect()
    }

    #[test]
    fn a_delegate_needs_a_principal_actors_and_an_allowlist_that_admits_them() {
        let lena = subjects(&["lena.example@example.net"]);
        let ok = Delegate::new(" Jordan.Example@example.net ", &lena, &lena).unwrap();
        assert_eq!(ok.principal, "jordan.example@example.net");
        assert_eq!(ok.actors, lena);
        // The shared shape: one endpoint, the principal on the
        // allowlist too, so his own connector keeps working.
        let both = subjects(&["jordan.example@example.net", "lena.example@example.net"]);
        Delegate::new("jordan.example@example.net", &lena, &both).unwrap();

        for (principal, actors, allowed, reason) in [
            ("jordan.example@example.net", vec![], lena.clone(), "empty"),
            ("not an address", lena.clone(), lena.clone(), "UPN"),
            (
                "jordan.example@example.net",
                lena.clone(),
                vec![],
                "ALLOWED_SUBJECTS",
            ),
            (
                "jordan.example@example.net",
                lena,
                subjects(&["someone.else@example.net"]),
                "not in",
            ),
            (
                "jordan.example@example.net",
                subjects(&["Jordan.Example@example.net"]),
                subjects(&["jordan.example@example.net"]),
                "never as the principal",
            ),
        ] {
            let error = Delegate::new(principal, &actors, &allowed).unwrap_err();
            assert!(error.to_string().contains(reason), "{reason}: {error}");
        }
    }

    #[test]
    fn the_requested_scopes_follow_the_mode() {
        let mut cfg = config(DEFAULT_TENANT).unwrap();
        assert_eq!(cfg.graph_scopes(), GRAPH_SCOPES);
        let owner = [
            "openid",
            "offline_access",
            "User.Read",
            "Mail.Read",
            "Calendars.Read",
            "Chat.Read",
            "Team.ReadBasic.All",
            "Channel.ReadBasic.All",
        ];
        assert_eq!(cfg.advertised_scopes(), owner);
        let lena = subjects(&["lena.example@example.net"]);
        cfg.delegate = Some(Delegate::new("jordan.example@example.net", &lena, &lena).unwrap());
        assert_eq!(cfg.graph_scopes(), DELEGATE_GRAPH_SCOPES);
        // One endpoint serves the owner too, so the delegate set extends his
        // and drops nothing: a Teams read that worked for the principal keeps working.
        let shared = [
            "Mail.ReadWrite.Shared",
            "Mail.Send.Shared",
            "Calendars.ReadWrite.Shared",
        ];
        assert_eq!(cfg.advertised_scopes(), [&owner[..], &shared].concat());
    }

    const EVERY_FAMILY: Families = Families::EVERY;

    #[test]
    fn a_family_switch_is_on_or_off_and_nothing_else() {
        assert!(!parse_family(ENV_TASKS, None).unwrap());
        assert!(!parse_family(ENV_TASKS, Some("off")).unwrap());
        assert!(parse_family(ENV_TASKS, Some("on")).unwrap());
        assert!(parse_family(ENV_TASKS, Some("ON")).unwrap());
        for refused in ["read", "write", "true", "1", ""] {
            let error = parse_family(ENV_TASKS, Some(refused)).unwrap_err();
            assert!(
                error.to_string().contains(ENV_TASKS),
                "{refused:?}: {error}"
            );
        }
    }

    /// **No family changes anything while it is off**, and each one, on,
    /// extends the set it joins and drops nothing, in every mode.
    #[test]
    fn families_add_their_scopes_only_when_on_and_drop_nothing() {
        let lena = subjects(&["lena.example@example.net"]);
        let delegate = Delegate::new("jordan.example@example.net", &lena, &lena).unwrap();
        for delegate in [None, Some(&delegate)] {
            for (sharepoint, responses) in [(false, false), (true, false), (false, true)] {
                if delegate.is_some() && responses {
                    continue;
                }
                let base = requested_scopes(delegate, sharepoint, responses, Families::default());
                let all = requested_scopes(delegate, sharepoint, responses, EVERY_FAMILY);
                assert_eq!(&all[..base.len()], base, "the base set is kept, in order");
                let added: Vec<_> = all[base.len()..].to_vec();
                // A family scope the base already asks for (`Sites.Read.All`
                // with SharePoint, `Calendars.ReadWrite` with event
                // responses) is asked once, in the base.
                let expected: Vec<_> = EVERY_FAMILY
                    .scopes(delegate.is_some())
                    .into_iter()
                    .filter(|scope| !base.contains(scope))
                    .collect();
                assert_eq!(added, expected);
                let advertised =
                    requested_advertised_scopes(delegate, sharepoint, responses, EVERY_FAMILY);
                for scope in all {
                    assert!(
                        advertised.contains(scope),
                        "{scope} requested, not advertised"
                    );
                }
            }
        }
    }

    /// The `.Shared` contacts scope is what lets an actor reach the
    /// principal's contacts, so it is requested on a delegate mount only.
    #[test]
    fn contacts_ask_for_the_shared_scope_only_on_a_delegate_mount() {
        let contacts = Families {
            contacts: true,
            ..Families::default()
        };
        assert_eq!(contacts.scopes(false), ["Contacts.ReadWrite"]);
        assert_eq!(
            contacts.scopes(true),
            ["Contacts.ReadWrite", "Contacts.ReadWrite.Shared"]
        );
        for (family, expected) in [
            (
                Families {
                    tasks: true,
                    ..Families::default()
                },
                TASKS_SCOPES,
            ),
            (
                Families {
                    teams_write: true,
                    ..Families::default()
                },
                TEAMS_WRITE_SCOPES,
            ),
            (
                Families {
                    meetings: true,
                    ..Families::default()
                },
                MEETINGS_SCOPES,
            ),
            (
                Families {
                    directory: true,
                    ..Families::default()
                },
                DIRECTORY_SCOPES,
            ),
            (
                Families {
                    mailbox_settings: true,
                    ..Families::default()
                },
                MAILBOX_SETTINGS_SCOPES,
            ),
        ] {
            assert_eq!(family.scopes(false), expected);
            assert_eq!(family.scopes(true), expected);
        }
    }

    #[test]
    fn sharepoint_is_off_unless_asked_for_and_never_write() {
        assert!(!parse_sharepoint(None).unwrap());
        assert!(!parse_sharepoint(Some("off")).unwrap());
        assert!(parse_sharepoint(Some("read")).unwrap());
        assert!(parse_sharepoint(Some("READ")).unwrap());
        for refused in ["write", "readwrite", "on", "true", "1", ""] {
            assert!(parse_sharepoint(Some(refused)).is_err(), "{refused:?}");
        }
    }

    /// **SharePoint adds exactly `Sites.Read.All`, in every mode, and only when
    /// it is on.**
    #[test]
    fn sharepoint_adds_one_delegated_scope_and_only_when_switched_on() {
        let mut cfg = config(DEFAULT_TENANT).unwrap();
        assert!(!cfg.sharepoint);
        assert_eq!(cfg.graph_scopes(), GRAPH_SCOPES);
        let lena = subjects(&["lena.example@example.net"]);
        let delegate = Delegate::new("jordan.example@example.net", &lena, &lena).unwrap();
        for (delegate, graph_off) in [
            (None, GRAPH_SCOPES),
            (Some(delegate), DELEGATE_GRAPH_SCOPES),
        ] {
            cfg.delegate = delegate;
            cfg.sharepoint = false;
            assert_eq!(cfg.graph_scopes(), graph_off);
            let advertised_off = cfg.advertised_scopes();
            cfg.sharepoint = true;
            let mut expected = graph_off.to_vec();
            expected.push("Sites.Read.All");
            assert_eq!(cfg.graph_scopes(), expected.as_slice());
            let mut expected = advertised_off.to_vec();
            expected.push("Sites.Read.All");
            assert_eq!(cfg.advertised_scopes(), expected.as_slice());
            for scope in cfg.graph_scopes() {
                assert!(
                    !scope.starts_with("Files.") && !scope.contains("ReadWrite.All"),
                    "{scope} is broader than reading"
                );
            }
        }
    }

    #[test]
    fn event_responses_are_off_unless_switched_on() {
        assert!(!parse_event_responses(None).unwrap());
        assert!(!parse_event_responses(Some("off")).unwrap());
        assert!(parse_event_responses(Some("on")).unwrap());
        assert!(parse_event_responses(Some("ON")).unwrap());
        for refused in ["write", "true", "1", "readwrite", ""] {
            assert!(parse_event_responses(Some(refused)).is_err(), "{refused:?}");
        }
    }

    /// **Event responses add exactly `Calendars.ReadWrite` to the owner's
    /// sets, and only when on.**
    #[test]
    fn event_responses_add_one_calendar_scope_to_the_owner_mount_only() {
        let mut cfg = config(DEFAULT_TENANT).unwrap();
        assert!(!cfg.event_responses);
        for sharepoint in [false, true] {
            cfg.sharepoint = sharepoint;
            cfg.event_responses = false;
            let graph_off = cfg.graph_scopes().to_vec();
            let advertised_off = cfg.advertised_scopes().to_vec();
            assert!(!graph_off.contains(&EVENT_RESPONSE_SCOPE));
            cfg.event_responses = true;
            let added: Vec<_> = cfg
                .graph_scopes()
                .iter()
                .filter(|scope| !graph_off.contains(scope))
                .collect();
            assert_eq!(added, [&"Calendars.ReadWrite"], "sharepoint {sharepoint}");
            assert_eq!(cfg.graph_scopes().len(), graph_off.len() + 1);
            let added: Vec<_> = cfg
                .advertised_scopes()
                .iter()
                .filter(|scope| !advertised_off.contains(scope))
                .collect();
            assert_eq!(added, [&"Calendars.ReadWrite"], "sharepoint {sharepoint}");
        }
        // A delegate deployment keeps its own set; the switch is refused with
        // it at boot, and the scope functions ignore it there regardless.
        let lena = subjects(&["lena.example@example.net"]);
        cfg.sharepoint = false;
        cfg.delegate = Some(Delegate::new("jordan.example@example.net", &lena, &lena).unwrap());
        assert_eq!(cfg.graph_scopes(), DELEGATE_GRAPH_SCOPES);
    }

    #[test]
    fn missing_client_id_is_valid_configuration() {
        let cfg = config(DEFAULT_TENANT).unwrap();
        assert!(cfg.client_id.is_none());
        assert!(cfg.dcr_client_id.is_none());
    }

    /// Every setting in the code is in the README table, and the other way round.
    #[test]
    fn the_readme_lists_every_setting() {
        let sources = [
            include_str!("config.rs"),
            include_str!("main.rs"),
            include_str!("oauth_redirect.rs"),
            include_str!("tool_access.rs"),
        ];
        let mut in_code: Vec<&str> = sources
            .iter()
            .flat_map(|source| source.split('"'))
            .filter(|text| {
                text.strip_prefix("M365_MCP_").is_some_and(|rest| {
                    !rest.is_empty() && rest.bytes().all(|b| b.is_ascii_uppercase() || b == b'_')
                })
            })
            .collect();
        in_code.sort_unstable();
        in_code.dedup();
        let mut in_readme: Vec<&str> = include_str!("../README.md")
            .lines()
            .filter_map(|line| {
                line.strip_prefix("| `")?
                    .split_once('`')
                    .map(|(name, _)| name)
            })
            .filter(|name| name.starts_with("M365_MCP_"))
            .collect();
        in_readme.sort_unstable();
        assert_eq!(in_code, in_readme);
    }

    #[test]
    fn every_setting_in_the_example_file_is_known() {
        let mut example: Vec<&str> = include_str!("../.env.example")
            .lines()
            .filter_map(|line| line.trim_start_matches("# ").split_once('='))
            .map(|(name, _)| name)
            .filter(|name| name.starts_with(PREFIX))
            .collect();
        example.sort_unstable();
        let mut known = KNOWN.to_vec();
        known.sort_unstable();
        assert_eq!(example, known);
    }
}
