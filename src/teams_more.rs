//! Chat message edits, deletions and undeletions, group chat renames, inline
//! images (hosted contents), and @mentions for the Teams send tools.
//!
//! Registered in [`crate::family`] under the Teams writes switch
//! (`M365_MCP_TEAMS_WRITE=on`) and, like the rest of that family, **always
//! the signed-in user's own**, on every mount: The delegate signed in edits the delegate's
//! messages, never the principal's.
//!
//! - An edit, delete or undelete reads the message first and goes ahead only
//!   when `from.user.id` is the caller's own id from `GET /me`, the guard
//!   `edit_channel_message` already uses. A channel message is also behind
//!   the joined-team guard.
//! - A chat message is deleted and undeleted under `/users/{own id}/chats/…`,
//!   the only route Microsoft documents for it; the id is whatever `GET /me`
//!   answered on that call, never an argument.
//! - A hosted content (an image pasted into a message) is bytes. It comes back
//!   as one embedded resource per part of at most [`PART_BYTES`], so no event
//!   exceeds the 1 MiB SSE cap Hermes' client enforces, and the bytes never
//!   reach model text.
//! - A mention notifies the person named. The body around it is taken as plain
//!   text and HTML-escaped here; only the `<at>` elements this module builds
//!   are markup.

use std::fmt::Write as _;
use std::sync::{Arc, LazyLock};

use base64::Engine;
use base64::engine::general_purpose::STANDARD;
use reqwest::Method;
use rmcp::handler::server::router::tool::ToolRouter;
use rmcp::handler::server::wrapper::Parameters;
use rmcp::model::{CallToolResult, ContentBlock, ResourceContents};
use rmcp::service::{RequestContext, RoleServer};
use rmcp::{ErrorData, schemars, tool, tool_router};
use serde::Deserialize;
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

use crate::attachments::{Fetched, PART_BYTES, PART_CACHE_TTL, PartCache, safe_mime};
use crate::delegate::{caller_username, refuse, write_error};
use crate::family::Family;
use crate::mcp::{M365McpService, field, map_graph_error, segment, structured, token_from_ctx};
use crate::teams::validated_id;
use crate::teams_members::Me;
use crate::teams_write::{message_path, require_authored_by, require_group_chat};
use crate::untrusted::Untrusted;

pub const FAMILY: Family = Family {
    name: "teams_write",
    router: M365McpService::teams_more_router,
    capability: CAPABILITY,
    delegate_capability: DELEGATE_CAPABILITY,
    delegate_writes: &[],
    routed_reads: &[],
    own_reads: &["get_message_hosted_content"],
    own_writes: &[
        "edit_chat_message",
        "delete_chat_message",
        "undelete_chat_message",
        "undelete_channel_message",
        "rename_chat",
    ],
    lookups: &[],
};

const CAPABILITY: &str = " Also with Teams writes: edit_chat_message, delete_chat_message and \
     undelete_chat_message change only your own messages in your own chats, \
     undelete_channel_message restores your own deleted channel message in a team you joined, \
     rename_chat renames a group chat you are in, and get_message_hosted_content reads an image \
     pasted into a chat or channel message; send_chat_message, send_channel_message and \
     reply_to_channel_message can @mention people, which notifies them.";

const DELEGATE_CAPABILITY: &str = " Also with Teams writes, as you, whoever is signed in: \
     edit_chat_message, delete_chat_message and undelete_chat_message change only your own \
     messages in your own chats, undelete_channel_message restores your own deleted channel \
     message in a team you joined, rename_chat renames a group chat you are in, and \
     get_message_hosted_content reads an image pasted into a chat or channel message; \
     send_chat_message, send_channel_message and reply_to_channel_message can @mention people, \
     which notifies them.";

/// The largest inline image read. Microsoft documents no ceiling for hosted
/// contents; this is a safety bound chosen here.
pub const MAX_HOSTED_CONTENT_BYTES: usize = 8 * 1024 * 1024;

/// A hosted content id is base64 of a descriptor and can be long.
const MAX_HOSTED_ID_CHARS: usize = 2048;

/// Graph's documented ceiling on a group chat's topic.
const MAX_TOPIC_CHARS: usize = 250;

/// Mentions in one message. A safety bound chosen here, not Graph's.
pub const MAX_MENTIONS: usize = 20;

/// The body ceiling `item_body` applies to every other send, kept here for
/// the escaped body a mention builds.
const MAX_MENTION_BODY_BYTES: usize = 1024 * 1024;

/// A mention's display text.
const MAX_MENTION_NAME_CHARS: usize = 100;

/// Fetched inline images, so the later parts of one image are cut from the
/// same bytes. Keyed by the signed-in `tenant/subject` and the message path,
/// so a part is only ever served to the user Graph already answered.
static HOSTED: LazyLock<PartCache> =
    LazyLock::new(|| PartCache::with_limits(PART_CACHE_TTL, 16 * 1024 * 1024));

const CHECK_CHAT: &str = "Read the chat with list_chat_messages before trying again";
const CHECK_CHANNEL: &str = "Read the message with list_channel_messages or \
     list_channel_replies before trying again";

#[derive(Debug, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct EditChatMessageParams {
    /// A chat id from `list_chats`; you must be a member.
    pub chat_id: String,
    /// The message's id, from `list_chat_messages`. It must be yours.
    pub message_id: String,
    /// The new text, replacing the whole body.
    pub content: String,
    /// `text` (the default) or `html`.
    pub content_type: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct ChatMessageRefParams {
    /// A chat id from `list_chats`; you must be a member.
    pub chat_id: String,
    /// The message's id, from `list_chat_messages`. It must be yours.
    pub message_id: String,
}

// Every field is an id because the message is addressed by four of them, and
// the names match the other channel tools' arguments.
#[allow(clippy::struct_field_names)]
#[derive(Debug, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct UndeleteChannelMessageParams {
    /// A team id from `list_joined_teams`; the team must be one you joined.
    pub team_id: String,
    /// A channel id from `list_channels`.
    pub channel_id: String,
    /// The thread root's id, from `list_channel_messages`.
    pub message_id: String,
    /// To restore a reply rather than the root: the reply's id.
    pub reply_id: Option<String>,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct RenameChatParams {
    /// A group chat id from `list_chats`; you must be a member.
    pub chat_id: String,
    /// The new title: at most 250 characters, no `:`.
    pub topic: String,
}

#[derive(Debug, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct HostedContentParams {
    /// For an image in a chat message: the chat id from `list_chats`. Give
    /// either this or `team_id` and `channel_id`.
    pub chat_id: Option<String>,
    /// For an image in a channel message: a team you joined.
    pub team_id: Option<String>,
    /// With `team_id`: the channel id from `list_channels`.
    pub channel_id: Option<String>,
    /// The message's id (the thread root's for a channel reply).
    pub message_id: String,
    /// For an image in a channel reply: the reply's id.
    pub reply_id: Option<String>,
    /// One of the message's `hostedContentIds`.
    pub hosted_content_id: String,
    /// Which part, from 1; omit for the first. Each result says `nextPart`.
    pub part: Option<u32>,
}

/// One person to @mention. The message text names where each mention goes
/// with `{@0}`, `{@1}` and so on, by position in this list.
#[derive(Debug, Clone, Deserialize, schemars::JsonSchema)]
#[serde(deny_unknown_fields)]
pub struct MentionParam {
    /// The person's Entra object id (the `userId` `list_chat_members` or
    /// `get_user` returns), a GUID.
    pub user_id: String,
    /// The text shown for the mention, usually their display name.
    pub display_name: String,
}

#[tool_router(router = teams_more_writes, vis = "pub")]
impl M365McpService {
    #[tool(
        description = "Replace the text of one of your own messages in a Teams chat you are in. The message is read first and refused unless you wrote it; a deleted message is refused too. Everybody in the chat sees the edit. Sent once; if the outcome is reported unknown, read the chat before editing again.",
        annotations(
            title = "Edit chat message",
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = true
        )
    )]
    async fn edit_chat_message(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<EditChatMessageParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "edit_chat_message";
        let path = chat_message_path(&params.chat_id, &params.message_id)?;
        crate::mcp::require_nonempty(&params.content, "content")?;
        let body = json!({
            "body": crate::delegate::item_body(&params.content, params.content_type.as_deref())?
        });
        let me = self.signed_in_user(&ctx).await?;
        let message = self.get(&ctx, &path).await?;
        require_authored_by(tool, &message, &me)?;
        self.write(&ctx, Method::PATCH, &path, Some(body))
            .await
            .map_err(|error| write_error(&error, CHECK_CHAT))?;
        tracing::info!(tool, "graph write accepted");
        structured(json!({
            "edited": true,
            "chatId": params.chat_id,
            "messageId": params.message_id,
            "editedAs": caller_username(&ctx),
        }))
    }

    #[tool(
        description = "Delete one of your own messages in a Teams chat you are in (Graph's softDelete: it shows as deleted and undelete_chat_message can restore it). The message is read first and refused unless you wrote it; an already deleted message is refused. Sent once.",
        annotations(
            title = "Delete chat message",
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = false,
            open_world_hint = true
        )
    )]
    async fn delete_chat_message(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<ChatMessageRefParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "delete_chat_message";
        let path = chat_message_path(&params.chat_id, &params.message_id)?;
        let me = self.signed_in_user(&ctx).await?;
        let message = self.get(&ctx, &path).await?;
        require_authored_by(tool, &message, &me)?;
        let action = own_chat_action(&me, &params.chat_id, &params.message_id, "softDelete")?;
        self.write(&ctx, Method::POST, &action, None)
            .await
            .map_err(|error| write_error(&error, CHECK_CHAT))?;
        tracing::info!(tool, "graph write accepted");
        structured(json!({
            "deleted": true,
            "chatId": params.chat_id,
            "messageId": params.message_id,
            "deletedAs": caller_username(&ctx),
        }))
    }

    #[tool(
        description = "Restore one of your own deleted messages in a Teams chat you are in (Graph's undoSoftDelete). The message is read first and refused unless it is deleted and you wrote it. Sent once.",
        annotations(
            title = "Undelete chat message",
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = true
        )
    )]
    async fn undelete_chat_message(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<ChatMessageRefParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "undelete_chat_message";
        let path = chat_message_path(&params.chat_id, &params.message_id)?;
        let me = self.signed_in_user(&ctx).await?;
        let message = self.get(&ctx, &path).await?;
        require_deleted_and_authored_by(tool, &message, &me)?;
        let action = own_chat_action(&me, &params.chat_id, &params.message_id, "undoSoftDelete")?;
        self.write(&ctx, Method::POST, &action, None)
            .await
            .map_err(|error| write_error(&error, CHECK_CHAT))?;
        tracing::info!(tool, "graph write accepted");
        structured(json!({
            "restored": true,
            "chatId": params.chat_id,
            "messageId": params.message_id,
            "restoredAs": caller_username(&ctx),
        }))
    }

    #[tool(
        description = "Restore one of your own deleted messages, a thread root or, with `reply_id`, a reply, in a channel of a team you have joined (Graph's undoSoftDelete). The message is read first and refused unless it is deleted and you wrote it. Refused, before anything is read, for a team that is not in your own /me/joinedTeams. Sent once.",
        annotations(
            title = "Undelete channel message",
            read_only_hint = false,
            destructive_hint = false,
            idempotent_hint = false,
            open_world_hint = true
        )
    )]
    async fn undelete_channel_message(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<UndeleteChannelMessageParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "undelete_channel_message";
        let path = message_path(
            &params.team_id,
            &params.channel_id,
            &params.message_id,
            params.reply_id.as_deref(),
        )?;
        let team_id = validated_id(&params.team_id, "team_id")?;
        self.require_joined_team(&ctx, tool, &team_id).await?;
        let me = self.signed_in_user(&ctx).await?;
        let message = self.get(&ctx, &path).await?;
        require_deleted_and_authored_by(tool, &message, &me)?;
        self.write(&ctx, Method::POST, &format!("{path}/undoSoftDelete"), None)
            .await
            .map_err(|error| write_error(&error, CHECK_CHANNEL))?;
        tracing::info!(tool, "graph write accepted");
        structured(json!({
            "restored": true,
            "teamId": params.team_id,
            "channelId": params.channel_id,
            "messageId": params.message_id,
            "replyId": params.reply_id,
            "restoredAs": caller_username(&ctx),
        }))
    }

    #[tool(
        description = "Rename a Teams group chat you are in: at most 250 characters, no `:`. The chat is read first; a one-on-one or meeting chat is refused, since Graph takes a topic only for a group chat. Every member sees the new name. Sent once.",
        annotations(
            title = "Rename chat",
            read_only_hint = false,
            destructive_hint = true,
            idempotent_hint = true,
            open_world_hint = true
        )
    )]
    async fn rename_chat(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<RenameChatParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "rename_chat";
        let chat_id = validated_id(&params.chat_id, "chat_id")?;
        let topic = chat_topic(&params.topic)?;
        let path = format!("/chats/{chat_id}");
        let chat = self.get(&ctx, &path).await?;
        require_group_chat(tool, &chat)?;
        self.write(&ctx, Method::PATCH, &path, Some(json!({ "topic": topic })))
            .await
            .map_err(|error| {
                write_error(
                    &error,
                    "Read the chat with list_chats before renaming again",
                )
            })?;
        tracing::info!(tool, "graph write accepted");
        structured(json!({
            "renamed": true,
            "chatId": chat_id,
            "topic": topic,
            "renamedAs": caller_username(&ctx),
        }))
    }
}

#[tool_router(router = teams_more_reads, vis = "pub")]
impl M365McpService {
    #[tool(
        description = "Read an image (or other hosted content) pasted into a Teams chat or channel message: give `chat_id`, or `team_id` and `channel_id` (a team you joined), the `message_id` (and `reply_id` for a channel reply) and a `hosted_content_id` from the message's `hostedContentIds`. The bytes come back in an embedded resource (a client such as Hermes saves it as a file and gives you its path), never in text, in parts of at most 512 KiB: when `parts` is 1 that resource is the image; otherwise call again with `part` set to `nextPart` until it is null, concatenate the parts in order and check `sha256`. Refuses content over 8 MiB.",
        annotations(
            title = "Get message hosted content",
            read_only_hint = true,
            destructive_hint = false,
            idempotent_hint = true,
            open_world_hint = false
        )
    )]
    async fn get_message_hosted_content(
        &self,
        ctx: RequestContext<RoleServer>,
        Parameters(params): Parameters<HostedContentParams>,
    ) -> Result<CallToolResult, ErrorData> {
        let tool = "get_message_hosted_content";
        let hosted_id = hosted_content_id(&params.hosted_content_id)?;
        let message = match (&params.chat_id, &params.team_id, &params.channel_id) {
            (Some(chat), None, None) => {
                if params.reply_id.is_some() {
                    return Err(ErrorData::invalid_params(
                        "reply_id is for a channel reply; a chat message has no replies",
                        None,
                    ));
                }
                chat_message_path(chat, &params.message_id)?
            }
            (None, Some(team), Some(channel)) => {
                let path = message_path(
                    team,
                    channel,
                    &params.message_id,
                    params.reply_id.as_deref(),
                )?;
                let team_id = validated_id(team, "team_id")?;
                self.require_joined_team(&ctx, tool, &team_id).await?;
                path
            }
            _ => {
                return Err(ErrorData::invalid_params(
                    "give chat_id for a chat message, or team_id and channel_id for a channel \
                     message, and nothing else",
                    None,
                ));
            }
        };
        let path = format!("{message}/hostedContents/{}/$value", segment(hosted_id));
        let key = PartCache::key(
            crate::mcp::caller_subject(&ctx).as_deref(),
            "teams-hosted-content",
            &message,
            hosted_id,
        );
        let file = if let Some(file) = key.as_deref().and_then(|key| HOSTED.get(key)) {
            file
        } else {
            let token = token_from_ctx(&ctx)?;
            let fetched = self
                .graph
                .get_bytes(&token.0, &path, MAX_HOSTED_CONTENT_BYTES)
                .await
                .map_err(|error| {
                    if error.status.is_none() && error.message.contains("ceiling") {
                        ErrorData::invalid_params(
                            format!(
                                "this hosted content is larger than this server's \
                                 {MAX_HOSTED_CONTENT_BYTES}-byte limit and was not read"
                            ),
                            None,
                        )
                    } else {
                        map_graph_error(&error)
                    }
                })?;
            let sha256 = hex::encode(Sha256::digest(&fetched.bytes));
            let file = Arc::new(Fetched {
                id: json!(hosted_id),
                name: Value::Null,
                content_type: json!(fetched.content_type),
                declared_size: Value::Null,
                bytes: fetched.bytes,
                sha256,
                extracted: None,
            });
            if let Some(key) = key {
                HOSTED.put(key, file.clone());
            }
            file
        };
        hosted_part(&file, params.part, &message)
    }
}

impl M365McpService {
    /// Every tool of this module, under the Teams writes switch.
    pub fn teams_more_router() -> ToolRouter<Self> {
        let mut router = Self::teams_more_writes();
        router += Self::teams_more_reads();
        router
    }
}

/// `/chats/{chat}/messages/{message}`, both ids validated.
fn chat_message_path(chat_id: &str, message_id: &str) -> Result<String, ErrorData> {
    let chat = validated_id(chat_id, "chat_id")?;
    let message = validated_id(message_id, "message_id")?;
    Ok(format!("/chats/{chat}/messages/{message}"))
}

/// `/users/{own id}/chats/{chat}/messages/{message}/{action}`: the only route
/// Microsoft documents for deleting or restoring a chat message. The user is
/// the caller, from `GET /me`, checked to be a plain object id.
fn own_chat_action(
    me: &Me,
    chat_id: &str,
    message_id: &str,
    action: &str,
) -> Result<String, ErrorData> {
    if !is_object_id(&me.id) {
        return Err(ErrorData::internal_error(
            "Microsoft Graph did not return a plain object id for the signed-in user, so no \
             route under /users/ is built and nothing was written",
            None,
        ));
    }
    let chat = validated_id(chat_id, "chat_id")?;
    let message = validated_id(message_id, "message_id")?;
    Ok(format!(
        "/users/{}/chats/{chat}/messages/{message}/{action}",
        me.id
    ))
}

/// A restore needs a message that **is** deleted and that the caller wrote.
fn require_deleted_and_authored_by(tool: &str, message: &Value, me: &Me) -> Result<(), ErrorData> {
    let deleted = message
        .get("deletedDateTime")
        .is_some_and(|value| !value.is_null());
    if !deleted {
        return Err(refuse(
            tool,
            "this message is not deleted, so there is nothing to restore".to_owned(),
        ));
    }
    match message.pointer("/from/user/id").and_then(Value::as_str) {
        Some(id) if id.eq_ignore_ascii_case(&me.id) => Ok(()),
        Some(_) => Err(refuse(
            tool,
            "this message was written by somebody else; only your own messages can be restored \
             here"
                .to_owned(),
        )),
        None => Err(refuse(
            tool,
            "this deleted message names no user as its author, so it is not shown to be yours \
             and is not restored here"
                .to_owned(),
        )),
    }
}

/// A group chat's new title, as Graph allows it.
fn chat_topic(raw: &str) -> Result<String, ErrorData> {
    let topic = raw.trim();
    crate::mcp::require_nonempty(topic, "topic")?;
    if topic.chars().count() > MAX_TOPIC_CHARS {
        return Err(ErrorData::invalid_params(
            format!("topic is longer than Graph's {MAX_TOPIC_CHARS} characters"),
            None,
        ));
    }
    if topic.contains(':') {
        return Err(ErrorData::invalid_params(
            "topic contains ':', which Graph does not allow in a chat title",
            None,
        ));
    }
    if topic.chars().any(char::is_control) {
        return Err(ErrorData::invalid_params(
            "topic contains a control character",
            None,
        ));
    }
    Ok(topic.to_owned())
}

/// A hosted content id: base64 (with `+`, `/`, `=`, or the URL-safe `-`,
/// `_`), sent percent-encoded as one segment. Anything else is refused.
pub fn hosted_content_id(raw: &str) -> Result<&str, ErrorData> {
    let refuse = |why: &str| {
        ErrorData::invalid_params(
            format!("hosted_content_id is not a hosted content id: {why}"),
            None,
        )
    };
    if raw.is_empty() {
        return Err(refuse("it is empty"));
    }
    if raw.len() > MAX_HOSTED_ID_CHARS {
        return Err(refuse(&format!(
            "it is longer than this server's {MAX_HOSTED_ID_CHARS}-character safety bound"
        )));
    }
    if raw.contains("..") {
        return Err(refuse("it contains a path traversal"));
    }
    if !raw
        .chars()
        .all(|c| c.is_ascii_alphanumeric() || "+/=-_".contains(c))
    {
        return Err(refuse(
            "it contains a character base64 does not use (whitespace, a percent escape or a \
             separator)",
        ));
    }
    Ok(raw)
}

/// A plain Entra object id: 8-4-4-4-12 hex digits.
pub fn is_object_id(raw: &str) -> bool {
    let groups: Vec<&str> = raw.split('-').collect();
    groups.len() == 5
        && groups
            .iter()
            .zip([8, 4, 4, 4, 12])
            .all(|(group, len)| group.len() == len && group.chars().all(|c| c.is_ascii_hexdigit()))
}

/// One part of an inline image as a tool result: metadata in
/// `structuredContent` and the bytes in one embedded resource blob.
fn hosted_part(
    file: &Fetched,
    part: Option<u32>,
    message: &str,
) -> Result<CallToolResult, ErrorData> {
    let parts = file.parts();
    let requested = part.unwrap_or(1);
    let index = usize::try_from(requested).unwrap_or(usize::MAX);
    if index == 0 || index > parts {
        return Err(ErrorData::invalid_params(
            format!(
                "part {requested} is out of range; this content has {parts} part{}, numbered \
                 from 1",
                if parts == 1 { "" } else { "s" }
            ),
            None,
        ));
    }
    let start = (index - 1) * PART_BYTES;
    let end = (start + PART_BYTES).min(file.bytes.len());
    let slice = &file.bytes[start..end];
    let mime = safe_mime(&file.content_type);
    let extension = match mime.as_str() {
        "image/png" => "png",
        "image/jpeg" => "jpg",
        "image/gif" => "gif",
        "image/webp" => "webp",
        _ => "bin",
    };
    let (resource_name, resource_mime) = if parts == 1 {
        (format!("hosted-content.{extension}"), mime.clone())
    } else {
        (
            format!("hosted-content.{extension}.part-{index:02}-of-{parts:02}"),
            "application/octet-stream".to_owned(),
        )
    };
    let mut result = structured(json!({
        "message": message,
        "mimeType": mime,
        "size": file.bytes.len(),
        "sha256": file.sha256,
        "part": index,
        "parts": parts,
        "partOffset": start,
        "partBytes": slice.len(),
        "partSha256": hex::encode(Sha256::digest(slice)),
        "nextPart": (index < parts).then(|| index + 1),
        "delivery": "The bytes of this part are in the embedded resource next to this \
                     metadata, never in text. When parts is 1 that resource is the content \
                     itself. Otherwise call get_message_hosted_content again with \
                     part=nextPart until it is null, concatenate the parts in order 1..parts \
                     byte for byte, and check the result against sha256.",
    }))?;
    result.content.push(ContentBlock::resource(
        ResourceContents::BlobResourceContents {
            uri: format!("m365-teams:///{resource_name}"),
            mime_type: Some(resource_mime),
            blob: STANDARD.encode(slice),
            meta: None,
        },
    ));
    Ok(result)
}

/// The body and `mentions` array of a message that @mentions people.
///
/// `content` is plain text: it is HTML-escaped and its line breaks become
/// `<br>`, and each `{@N}` is replaced by an `<at id="N">` element naming
/// `mentions[N]`. Every mention must be placed exactly once and no placeholder
/// may name a mention that is not in the list, so nobody is notified who is
/// not visibly named, and nobody named is left out of the array.
pub fn mention_body(
    content: &str,
    content_type: Option<&str>,
    mentions: &[MentionParam],
) -> Result<(Value, Value), ErrorData> {
    if content_type.is_some_and(|kind| !kind.eq_ignore_ascii_case("text")) {
        return Err(ErrorData::invalid_params(
            "with mentions the content is plain text (content_type text or omitted); the \
             mention markup is built here",
            None,
        ));
    }
    let names = mention_names(mentions)?;
    let mut html = String::with_capacity(content.len() + 64);
    let mut used = vec![0_usize; mentions.len()];
    let mut rest = content;
    while let Some(open) = rest.find("{@") {
        html.push_str(&escape_text(&rest[..open]));
        let after = &rest[open + 2..];
        let Some(close) = after.find('}') else {
            return Err(ErrorData::invalid_params(
                "content has a `{@` with no closing `}`",
                None,
            ));
        };
        let index: usize = after[..close].parse().map_err(|_| {
            ErrorData::invalid_params(
                format!(
                    "content has `{{@{}}}`, which is not a mention placeholder; use {{@0}}, \
                     {{@1}} … by position in mentions",
                    &after[..close]
                ),
                None,
            )
        })?;
        let Some(name) = names.get(index) else {
            return Err(ErrorData::invalid_params(
                format!("content places {{@{index}}} but mentions has no entry {index}"),
                None,
            ));
        };
        used[index] += 1;
        let _ = write!(html, "<at id=\"{index}\">{}</at>", escape_text(name));
        rest = &after[close + 1..];
    }
    html.push_str(&escape_text(rest));
    if let Some(index) = used.iter().position(|count| *count != 1) {
        return Err(ErrorData::invalid_params(
            format!(
                "mentions[{index}] is placed {} times in content; place each mention exactly \
                 once with {{@{index}}}",
                used[index]
            ),
            None,
        ));
    }
    if html.len() > MAX_MENTION_BODY_BYTES {
        return Err(ErrorData::invalid_params(
            "the message is over the body ceiling",
            None,
        ));
    }
    let array: Vec<Value> = mentions
        .iter()
        .zip(&names)
        .enumerate()
        .map(|(index, (mention, name))| {
            json!({
                "id": index,
                "mentionText": name,
                "mentioned": {"user": {
                    "id": mention.user_id.to_ascii_lowercase(),
                    "displayName": name,
                    "userIdentityType": "aadUser",
                }},
            })
        })
        .collect();
    Ok((
        json!({ "contentType": "html", "content": html }),
        Value::Array(array),
    ))
}

/// Each mention's display text, checked; the ids are checked too.
fn mention_names(mentions: &[MentionParam]) -> Result<Vec<String>, ErrorData> {
    if mentions.len() > MAX_MENTIONS {
        return Err(ErrorData::invalid_params(
            format!("at most {MAX_MENTIONS} mentions in one message"),
            None,
        ));
    }
    let mut names = Vec::with_capacity(mentions.len());
    for (index, mention) in mentions.iter().enumerate() {
        if !is_object_id(&mention.user_id) {
            return Err(ErrorData::invalid_params(
                format!(
                    "mentions[{index}].user_id is not an Entra object id (a GUID, which \
                     list_chat_members returns as `userId` and find_people as `id`)"
                ),
                None,
            ));
        }
        let name = mention.display_name.trim();
        if name.is_empty()
            || name.chars().count() > MAX_MENTION_NAME_CHARS
            || name.chars().any(char::is_control)
        {
            return Err(ErrorData::invalid_params(
                format!(
                    "mentions[{index}].display_name must be 1 to {MAX_MENTION_NAME_CHARS} \
                     characters with no control characters"
                ),
                None,
            ));
        }
        names.push(name.to_owned());
    }
    Ok(names)
}

/// The body a send tool posts: plain `item_body`, or with `mentions` the
/// escaped text and its `mentions` array.
pub fn send_body(
    content: &str,
    content_type: Option<&str>,
    mentions: Option<&[MentionParam]>,
) -> Result<Value, ErrorData> {
    match mentions {
        Some(mentions) if !mentions.is_empty() => {
            let (body, array) = mention_body(content, content_type, mentions)?;
            Ok(json!({ "body": body, "mentions": array }))
        }
        _ => Ok(json!({ "body": crate::delegate::item_body(content, content_type)? })),
    }
}

/// Text as HTML: `& < > " '` escaped, line breaks as `<br>`.
fn escape_text(text: &str) -> String {
    crate::sharepoint_pages::escape(text)
        .replace('\r', "")
        .replace('\n', "<br>")
}

/// The call fields of a Teams call system message, or `None` for any other
/// event. `callId` and `callTranscriptICalUid` are identifiers and are
/// validated; the recording link must be https on a Microsoft host; names are
/// wrapped. Microsoft's pages define these fields but do not say that
/// `callId` is the id `/me/adhocCalls/{id}` takes.
pub fn call_event(untrusted: &mut Untrusted, detail: &Value) -> Option<Value> {
    let kind = detail.get("@odata.type").and_then(Value::as_str)?;
    let kind = match kind {
        "#microsoft.graph.callStartedEventMessageDetail" => "callStarted",
        "#microsoft.graph.callEndedEventMessageDetail" => "callEnded",
        "#microsoft.graph.callTranscriptEventMessageDetail" => "callTranscript",
        "#microsoft.graph.callRecordingEventMessageDetail" => "callRecording",
        _ => return None,
    };
    let identifier = |key: &str, untrusted: &mut Untrusted| match detail.get(key) {
        Some(Value::String(raw)) if is_call_identifier(raw) => json!(raw),
        Some(Value::Null) | None => Value::Null,
        Some(_) => {
            untrusted.suspicious = true;
            Value::Null
        }
    };
    let call_id = identifier("callId", untrusted);
    let transcript = identifier("callTranscriptICalUid", untrusted);
    let initiator = untrusted.text(detail.pointer("/initiator/user/displayName"), "name");
    let organizer = untrusted.text(detail.pointer("/meetingOrganizer/user/displayName"), "name");
    let recording_url = untrusted.link(detail.get("callRecordingUrl"));
    let recording_name = untrusted.text(detail.get("callRecordingDisplayName"), "name");
    let participants: Vec<Value> = detail
        .get("callParticipants")
        .and_then(Value::as_array)
        .map(|all| {
            all.iter()
                .map(|participant| {
                    json!({
                        "userId": participant
                            .pointer("/participant/user/id")
                            .cloned()
                            .unwrap_or(Value::Null),
                        "displayName": untrusted
                            .text(participant.pointer("/participant/user/displayName"), "name"),
                    })
                })
                .collect()
        })
        .unwrap_or_default();
    Some(json!({
        "kind": kind,
        "callId": call_id,
        "callEventType": field(detail, "callEventType"),
        "callTranscriptICalUid": transcript,
        "callRecordingUrl": recording_url,
        "callRecordingDisplayName": recording_name,
        "callRecordingStatus": field(detail, "callRecordingStatus"),
        "callRecordingDuration": field(detail, "callRecordingDuration"),
        "callDuration": field(detail, "callDuration"),
        "initiatorUserId": detail.pointer("/initiator/user/id").cloned().unwrap_or(Value::Null),
        "initiator": initiator,
        "meetingOrganizerUserId": detail
            .pointer("/meetingOrganizer/user/id")
            .cloned()
            .unwrap_or(Value::Null),
        "meetingOrganizer": organizer,
        "participants": participants,
    }))
}

/// A call id or a transcript iCal uid: letters, digits and `- _ . @ :`,
/// bounded. Microsoft's examples are GUIDs and long hex strings.
fn is_call_identifier(raw: &str) -> bool {
    (1..=256).contains(&raw.len())
        && !raw.contains("..")
        && raw
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || "-_.@:".contains(c))
}

#[cfg(test)]
#[path = "teams_more/tests.rs"]
mod tests;
