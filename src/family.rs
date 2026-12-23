//! The table most opt-in families register in, so the router, both server
//! descriptions and the routing test read **one** declaration per module.
//!
//! A module declares `pub const FAMILY: Family` and nothing else outside
//! itself. Six families (contacts, To Do, Teams writes,
//! meetings, directory, mailbox settings) keep their own wiring; the
//! extensions of three of them (chat triage, To Do checklists, inbox rules)
//! register here under their parent's switch.

use rmcp::handler::server::router::tool::ToolRouter;

use crate::config::Families;
use crate::mcp::M365McpService;

/// One family's tools, by routing class, and its description.
///
/// The classes are the ones `every_tool_on_the_shared_endpoint_is_classified_for_routing`
/// enforces: every tool the router carries is in exactly one, and only the
/// two write classes may have `readOnlyHint: false`.
#[derive(Clone, Copy)]
#[cfg_attr(not(test), allow(dead_code))]
pub struct Family {
    /// The `Families` field that switches it on.
    pub name: &'static str,
    /// The tools, all of them.
    pub router: fn() -> ToolRouter<M365McpService>,
    /// Appended to the owner mount's description while on.
    pub capability: &'static str,
    /// Appended to a delegate mount's description while on.
    pub delegate_capability: &'static str,
    /// Writes through `writing_for`: The principal's, by a configured actor
    /// only, on a delegate mount; `/me` on an owner mount.
    pub delegate_writes: &'static [&'static str],
    /// Reads through `reading_for`: The principal's for an actor, `/me`
    /// for everybody else.
    pub routed_reads: &'static [&'static str],
    /// Reads of the signed-in user's own data on every mount.
    pub own_reads: &'static [&'static str],
    /// Writes as the signed-in user, in their own data, on every mount.
    pub own_writes: &'static [&'static str],
    /// Tenant-wide lookups every member can see, never another user's data.
    pub lookups: &'static [&'static str],
}

impl Family {
    /// Whether it adds a write tool.
    pub const fn writes(&self) -> bool {
        !self.delegate_writes.is_empty() || !self.own_writes.is_empty()
    }
}

/// Every registered family with whether its switch is on, in one fixed order.
pub const fn registered(families: Families) -> [(bool, &'static Family); 19] {
    [
        (families.scheduling, &crate::scheduling::FAMILY),
        (families.rooms, &crate::rooms::FAMILY),
        (families.mail_triage, &crate::mail_triage::FAMILY),
        (families.mailbox_settings, &crate::mailbox_rules::FAMILY),
        (families.search, &crate::search::FAMILY),
        (families.presence, &crate::presence::FAMILY),
        (families.teams_write, &crate::teams_triage::FAMILY),
        (families.files_write, &crate::files_write::FAMILY),
        (families.sharepoint_write, &crate::sharepoint_write::FAMILY),
        (families.planner, &crate::planner::FAMILY),
        (families.onenote, &crate::onenote::FAMILY),
        (families.tasks, &crate::tasks_checklist::FAMILY),
        (families.self_writes, &crate::self_writes::FAMILY),
        (families.teams_write, &crate::teams_more::FAMILY),
        (families.meetings, &crate::meetings_more::FAMILY),
        (families.sharepoint_write, &crate::sharepoint_pages::FAMILY),
        (families.files_write, &crate::files_lifecycle::FAMILY),
        (families.contacts, &crate::contacts_extra::FAMILY),
        (families.profile, &crate::profile::FAMILY),
    ]
}

/// The switches with only `name` on.
#[cfg(test)]
pub fn alone(name: &str) -> Families {
    let mut families = Families::NONE;
    match name {
        "contacts" => families.contacts = true,
        "tasks" => families.tasks = true,
        "teams_write" => families.teams_write = true,
        "meetings" => families.meetings = true,
        "directory" => families.directory = true,
        "mailbox_settings" => families.mailbox_settings = true,
        "scheduling" => families.scheduling = true,
        "rooms" => families.rooms = true,
        "mail_triage" => families.mail_triage = true,
        "search" => families.search = true,
        "presence" => families.presence = true,
        "files_write" => families.files_write = true,
        "sharepoint_write" => families.sharepoint_write = true,
        "planner" => families.planner = true,
        "onenote" => families.onenote = true,
        "self_writes" => families.self_writes = true,
        "profile" => families.profile = true,
        other => unreachable!("no family {other}"),
    }
    families
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Each entry is switched by the field it names, so a family cannot be
    /// registered under another family's switch by a typo.
    #[test]
    fn every_entry_is_switched_by_the_field_it_names() {
        for (_, family) in registered(Families::NONE) {
            let on = registered(alone(family.name));
            assert!(
                on.iter()
                    .any(|(switched, entry)| *switched && entry.name == family.name),
                "{}",
                family.name
            );
        }
    }

    /// No tool is in two classes or two families.
    #[test]
    fn no_tool_is_declared_twice() {
        let mut seen = std::collections::BTreeSet::new();
        for (_, family) in registered(Families::EVERY) {
            for tool in family
                .delegate_writes
                .iter()
                .chain(family.routed_reads)
                .chain(family.own_reads)
                .chain(family.own_writes)
                .chain(family.lookups)
            {
                assert!(seen.insert(*tool), "{tool} is declared twice");
            }
        }
    }
}
