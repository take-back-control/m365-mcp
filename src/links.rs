//! The links in an HTML message body, which the text body drops.
//!
//! `get_message` reduces an HTML body to text, and an anchor's target is not
//! text, so a mail whose only copy of a document is a cloud link ("Project
//! Charter.pptx" pointing at SharePoint, `hasAttachments: false`) reached the
//! caller as the file's name with nowhere to find it. This pulls each
//! `<a href>` out of the same HTML: its visible text, its target and the
//! target's host. Both the text and the target were written by whoever sent
//! the mail, so the caller wraps them as outsider text like the body.

use crate::content_sandbox::{decode_entities, strip_html, visible_html};

/// The most links one message returns. A newsletter can carry hundreds; the
/// caller is told when the list was cut.
pub const MAX_LINKS: usize = 50;

/// A target longer than this is dropped rather than cut, because half a URL
/// is not a link.
const MAX_URL_BYTES: usize = 2048;

/// Visible text longer than this is cut on a character boundary.
const MAX_TEXT_CHARS: usize = 200;

/// Hosts whose links are files in somebody's cloud storage, matched on a dot
/// boundary.
const CLOUD_FILE_HOSTS: &[&str] = &[
    "sharepoint.com",
    "onedrive.live.com",
    "1drv.ms",
    "docs.google.com",
    "drive.google.com",
    "dropbox.com",
    "box.com",
];

#[derive(Debug, PartialEq, Eq)]
pub struct Link {
    pub text: String,
    pub url: String,
    pub host: String,
    pub cloud_file: bool,
}

/// The `http`/`https` links in `html`, in document order, one per target, at
/// most [`MAX_LINKS`]; the flag says whether more were found.
pub fn message_links(html: &str) -> (Vec<Link>, bool) {
    let html = visible_html(html);
    let html = html.as_str();
    let lower = html.to_ascii_lowercase();
    let mut links: Vec<Link> = Vec::new();
    let mut truncated = false;
    let mut cursor = 0;
    while let Some(offset) = lower[cursor..].find("<a") {
        let start = cursor + offset;
        let after = start + 2;
        if !lower[after..]
            .chars()
            .next()
            .is_some_and(|next| next.is_ascii_whitespace())
        {
            cursor = after;
            continue;
        }
        let Some(open_len) = lower[after..].find('>') else {
            break;
        };
        let open_end = after + open_len;
        let close = lower[open_end + 1..]
            .find("</a")
            .map_or(html.len(), |relative| open_end + 1 + relative);
        cursor = close.max(open_end + 1);
        let Some(target) = href(&html[after..open_end]) else {
            continue;
        };
        let target = unwrap_safelink(&decode_entities(target.trim()));
        let Some(host) = web_host(&target) else {
            continue;
        };
        if target.len() > MAX_URL_BYTES {
            continue;
        }
        let text: String = strip_html(&html[open_end + 1..close])
            .replace(['\u{200b}', '\u{feff}'], "")
            .split_whitespace()
            .collect::<Vec<_>>()
            .join(" ")
            .chars()
            .take(MAX_TEXT_CHARS)
            .collect();
        if let Some(seen) = links.iter_mut().find(|link| link.url == target) {
            if seen.text.is_empty() {
                seen.text = text;
            }
            continue;
        }
        if links.len() == MAX_LINKS {
            truncated = true;
            break;
        }
        links.push(Link {
            text,
            cloud_file: is_cloud_file_host(&host),
            url: target,
            host,
        });
    }
    (links, truncated)
}

/// The value of the `href` attribute in an opening tag's attribute text.
pub fn href(attributes: &str) -> Option<&str> {
    let lower = attributes.to_ascii_lowercase();
    let mut search = 0;
    while let Some(offset) = lower[search..].find("href") {
        let start = search + offset;
        search = start + 4;
        let boundary = start == 0
            || lower[..start]
                .chars()
                .next_back()
                .is_some_and(|before| before.is_ascii_whitespace());
        let rest = lower[search..].trim_start();
        if !boundary || !rest.starts_with('=') {
            continue;
        }
        let value_start = attributes.len() - rest.len() + 1;
        let value = attributes[value_start..].trim_start();
        return match value.chars().next() {
            Some(quote @ ('"' | '\'')) => value[1..].find(quote).map(|end| &value[1..=end]),
            Some(_) => Some(
                value
                    .split(|character: char| character.is_ascii_whitespace())
                    .next()
                    .unwrap_or_default(),
            ),
            None => None,
        };
    }
    None
}

/// Defender Safe Links wraps a target as
/// `https://*.safelinks.protection.outlook.com/?url=<encoded>&...`; the
/// wrapped target is what the sender linked.
fn unwrap_safelink(target: &str) -> String {
    let Ok(url) = url::Url::parse(target) else {
        return target.to_owned();
    };
    let wrapped = url.host_str().is_some_and(|host| {
        host.to_ascii_lowercase()
            .ends_with(".safelinks.protection.outlook.com")
    });
    if !wrapped {
        return target.to_owned();
    }
    url.query_pairs()
        .find(|(name, _)| name == "url")
        .map_or_else(|| target.to_owned(), |(_, value)| value.into_owned())
}

/// The lowercase host of an `http` or `https` URL, or `None` for anything
/// else (`mailto:`, `tel:`, `cid:`, a fragment, a relative path).
fn web_host(target: &str) -> Option<String> {
    let url = url::Url::parse(target).ok()?;
    if !matches!(url.scheme(), "http" | "https") {
        return None;
    }
    url.host_str().map(str::to_ascii_lowercase)
}

fn is_cloud_file_host(host: &str) -> bool {
    CLOUD_FILE_HOSTS
        .iter()
        .any(|known| host == *known || host.ends_with(&format!(".{known}")))
}

#[cfg(test)]
#[allow(clippy::unwrap_used, clippy::expect_used)]
mod tests {
    use super::*;

    /// OWA's file-link chiclet: a zero-width space either side of the file
    /// name, and no attachment.
    const CLOUD_LINK_MAIL: &str = "<html><body><div>I am attaching it for your review. \
        &#8203;<a href=\"https://contoso-my.sharepoint.com/:p:/g/personal/sudha/EaBc?e=x1&amp;at=9\" \
        data-auth=\"NotApplicable\" id=\"OWA1\">\u{200b}Project Charter - Freshworks for ITSM.pptx\
        </a>\u{200b}</div><div><a href='mailto:sudha@contoso.com'>mail me</a> \
        <a href=#top>top</a></div></body></html>";

    #[test]
    fn a_cloud_file_link_comes_back_with_its_name_target_and_host() {
        let (links, truncated) = message_links(CLOUD_LINK_MAIL);
        assert!(!truncated);
        assert_eq!(
            links,
            vec![Link {
                text: "Project Charter - Freshworks for ITSM.pptx".to_owned(),
                url: "https://contoso-my.sharepoint.com/:p:/g/personal/sudha/EaBc?e=x1&at=9"
                    .to_owned(),
                host: "contoso-my.sharepoint.com".to_owned(),
                cloud_file: true,
            }]
        );
    }

    #[test]
    fn safe_links_are_unwrapped_and_duplicates_kept_once() {
        let html = "<a href=\"https://eur01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.org%2Fdeck&amp;data=1\">\
                    </a><a HREF=\"https://example.org/deck\">the deck</a>\
                    <abbr title=x>no</abbr><a class=\"x\" href=https://example.net/a?b=1 >net</a>";
        let (links, _) = message_links(html);
        assert_eq!(links.len(), 2, "{links:?}");
        assert_eq!(links[0].url, "https://example.org/deck");
        assert_eq!(links[0].text, "the deck");
        assert!(!links[0].cloud_file);
        assert_eq!(links[1].url, "https://example.net/a?b=1");
        assert_eq!(links[1].host, "example.net");
    }

    #[test]
    fn an_attribute_merely_ending_in_href_is_not_the_target() {
        let html = "<a data-href=\"https://evil.example/\" href=\"https://good.example/\">x</a>";
        let (links, _) = message_links(html);
        assert_eq!(links[0].url, "https://good.example/");
    }

    #[test]
    fn the_list_is_capped_and_says_so() {
        let mut html = String::new();
        for index in 0..=MAX_LINKS {
            html.push_str("<a href=\"https://example.org/");
            html.push_str(&index.to_string());
            html.push_str("\">x</a>");
        }
        let (links, truncated) = message_links(&html);
        assert_eq!(links.len(), MAX_LINKS);
        assert!(truncated);
    }
}
