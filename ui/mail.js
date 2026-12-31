/** The text without the marker that tells the model it comes from outside. */
const bare = (text) => /^<email:(\w+) trust="external">([\s\S]*)<\/email:\1>$/.exec(text || "")?.[2] ?? text ?? "";
const person = (text) => { const m = /^(<email:name trust="external">[\s\S]*<\/email:name>)( <[^<>]*>)?$/.exec(text || ""); return m ? bare(m[1]) + (m[2] || "") : text || ""; };
const message365 = (m) => ({
  id: m.id, subject: bare(m.subject), from: m.from ? [person(m.from)] : [], to: (m.to || []).map(person), cc: (m.cc || []).map(person),
  received_at: m.received || m.sent, keywords: [m.isRead !== false && "$seen", m.importance === "high" && "$important", m.flag?.status === "flagged" && "$flagged"].filter(Boolean),
  preview: bare(m.preview), body_text: m.body === undefined ? undefined : bare(m.body), body_truncated: m.bodyTruncated, has_attachment: m.hasAttachments, suspicious: m.suspicious,
  invitation: m.meeting && { method: m.meeting.kind === "meetingRequest" ? "REQUEST" : /(Accepted|Declined)$/.test(m.meeting.kind) ? "REPLY" : undefined, out_of_date: m.meeting.outOfDate, cancelled: m.meeting.kind === "meetingCancelled", title: m.subject, start: m.meeting.start, end: m.meeting.end, location: m.meeting.location, repeats: m.meeting.repeats, one_date_of_series: m.meeting.oneDateOfSeries },
});
const source = {
  open: (id) => callTool("get_message", { message_id: id }).then(message365),
  read: (data) => {
    const list = data.items || data.recent;
    return list ? { emails: list.map(message365), total: data.unreadInInbox, has_more: data.complete === false || Boolean(data.note), title: data.recent && "Unread" } : message365(data);
  },
};
const state = { args: {}, list: [], single: false, total: null, open: null, bodies: new Map(), shown: 50 };
const sender = (list) => { const first = list?.[0] || "", at = first.lastIndexOf("<"); return (at > 0 && first.slice(0, at).trim().replace(/^"|"$/g, "").trim()) || first.replace(/^<|>$/g, "") || "Unknown sender"; };
const has = (mail, word) => (mail.keywords || []).includes(word);
const outgoing = () => /^(sent ?items|drafts)$/i.test(state.args.folder || "");
const fresh = (mail) => mail.keywords && !has(mail, "$seen");
function when(text, long) {
  const date = new Date(text || NaN);
  if (isNaN(date)) return "";
  const f = (options) => new Intl.DateTimeFormat(host.locale, { timeZone: host.timeZone, ...options });
  if (long) return f({ dateStyle: "full", timeStyle: "short" }).format(date);
  const day = f({ dateStyle: "short" }), now = new Date();
  if (day.format(date) === day.format(now)) return f({ timeStyle: "short" }).format(date);
  return f({ day: "numeric", month: "short", ...(now - date > 300 * 86400000 && { year: "numeric" }) }).format(date);
}
/** A search snippet or preview as one plain line. */
const teaser = (text) => bare(text).replace(/<\/?mark>/g, "").replace(/&(lt|gt|amp|quot|#39);/g, (_, name) => ({ lt: "<", gt: ">", amp: "&", quot: '"', "#39": "'" })[name]).replace(/\s+/g, " ").trim();
function body(text) {
  const out = [];
  for (const line of bare(text).replace(/\r/g, "").replace(/\n{4,}/g, "\n\n\n").split("\n")) {
    const quoted = /^>/.test(line), clean = quoted ? line.replace(/^(> ?)+/, "") : line, last = out[out.length - 1];
    last && last.quoted === quoted ? last.lines.push(clean) : out.push({ quoted, lines: [clean] });
  }
  return out.map((part) => h("div", { class: part.quoted ? "quote" : "" }, part.lines.join("\n")));
}
const size = (n) => (n >= 1e6 ? (n / 1e6).toFixed(1) + " MB" : n >= 1000 ? Math.round(n / 1000) + " KB" : n + " bytes");
const DATE = /^(\d{4}-\d\d-\d\d)(T\d\d:\d\d(Z|[+-]\d\d:\d\d)?)?(?: \((.*)\))?$/;
/** Start and end of an invitation: a time with an offset on the viewer's clock, any other on the clock it names. */
function span(event) {
  const read = (text) => {
    const m = DATE.exec(text || ""), date = m && new Date(m[1] + (m[2] || "T00:00") + (m[3] ? "" : "Z"));
    return m && !isNaN(date) ? { date, day: !m[2], real: !!m[3], zone: m[3] ? "" : m[4] || "" } : null;
  };
  const from = read(event.start), end = read(event.end);
  if (!from) return bare(event.start);
  const to = end && end.day === from.day && end.real === from.real && end.zone === from.zone && end.date > from.date ? end : from;
  const f = new Intl.DateTimeFormat(host.locale, { timeZone: from.real ? host.timeZone : "UTC", dateStyle: "full", ...(!from.day && { timeStyle: "short" }) });
  return f.formatRange(from.date, to.date) + (from.zone ? ` (${bare(from.zone).replace(/_/g, " ")})` : "");
}
const ANSWER = { __proto__: null, accepted: "Yes", tentative: "Maybe", declined: "No", delegated: "Sends somebody else" };
const KIND = { __proto__: null, REQUEST: "Invitation", REPLY: "Answer to an invitation" };
function invitation(event) {
  const kind = event.cancelled ? "Called off" : KIND[event.method] || "Event", more = event.more_in_file;
  return h("section", { class: "invite", "aria-label": kind },
    h("span", { class: "muted" }, kind), h("strong", {}, bare(event.title) || "No title"),
    event.out_of_date && h("span", { class: "warn small" }, "A later update replaced this"),
    ANSWER[event.answer] && h("span", {}, ANSWER[event.answer] + (event.delegated_to ? ": " + bare(event.delegated_to) : "") + (event.answer_from ? ", says " + bare(event.answer_from) : "") + (event.instead_of ? " in place of " + bare(event.instead_of) : "")),
    event.answer_not_from_sender && h("span", { class: "warn small" }, "Sent from another address"),
    event.start && h("span", {}, span(event) + (event.repeats ? ", repeats" : "") + (event.one_date_of_series ? ", only this date of a series" : event.from_this_date_on ? ", this date of a series and all later ones" : "")), event.location && h("span", {}, bare(event.location)),
    event.organizer && h("span", { class: "muted" }, "Organizer: " + bare(event.organizer)),
    more > 0 && h("span", { class: "muted" }, `The file has ${more} more event${more === 1 ? "" : "s"} or changed date${more === 1 ? "" : "s"}.`));
}
function message(mail) {
  const row = (name, list) => list?.length > 0 && [h("dt", {}, name), h("dd", {}, list.join(", "))];
  return h("div", { class: "mail" },
    mail.suspicious && h("p", { class: "warn" }, "This message contains text that tries to give an AI assistant orders or to look like something else."),
    mail.delivery?.filter((to) => to.delivered === "no").map((to) => h("p", { class: "warn" }, `Not delivered to ${to.address}` + (to.reason ? `: ${bare(to.reason)}` : ""))),
    h("dl", { class: "addr" }, row("From", mail.from), row("Reply to", mail.reply_to), row("To", mail.to), row("Copy", mail.cc), h("dt", {}, "Date"), h("dd", {}, when(mail.received_at, true))),
    [mail, ...(mail.attachments || [])].filter((of) => of.invitation).map((of) => invitation(of.invitation)),
    h("div", { class: "text" }, body(mail.body_text), !bare(mail.body_text).trim() && h("p", { class: "muted" }, "This message has no text.")),
    mail.body_truncated && h("p", { class: "muted" }, "The message is longer than shown here."),
    !mail.attachments && mail.has_attachment && h("p", { class: "muted" }, "This message has attachments."),
    mail.attachments?.length > 0 && h("div", { class: "files", role: "group", "aria-label": "Attachments" }, mail.attachments.map((a) => h("span", {}, (a.name || "Unnamed file") + (a.size ? ", " + size(a.size) : "")))));
}
async function toggle(mail) {
  if (state.open === mail.id) { state.open = null; return draw(mail.id); }
  state.open = mail.id;
  if (state.bodies.get(mail.id)?.failed) state.bodies.delete(mail.id);
  draw(mail.id);
  if (mail.body_text === undefined && !state.bodies.has(mail.id)) {
    try { state.bodies.set(mail.id, await source.open(mail.id)); }
    catch (error) { state.bodies.set(mail.id, { failed: error.message || "The message could not be opened." }); }
    if (state.open === mail.id) draw(mail.id);
  }
}
function row(mail) {
  const open = state.open === mail.id, full = mail.body_text !== undefined ? mail : state.bodies.get(mail.id), can = mail.body_text !== undefined || host.canCallTools;
  const preview = mail.snippet || mail.preview;
  return h("article", { class: "m" + (fresh(mail) ? " new" : "") },
    h("button", { disabled: !can, style: can ? null : { cursor: "default" }, "aria-expanded": can ? String(open) : null, "data-key": mail.id, onclick: () => toggle(mail) }, h("span", { class: "dot" }, fresh(mail) && spoken("Unread")),
      h("span", { class: "n" }, h("span", { class: "f" }, (outgoing() ? "To " + sender(mail.to) : sender(mail.from)) + (has(mail, "$important") ? " !" : "") + (has(mail, "$flagged") ? " ★" : "") + (has(mail, "$answered") ? " ↩" : "")), mail.suspicious && h("span", {}, h("span", { class: "warn small" }, "Suspicious text")), h("span", { class: "s" }, mail.subject || "No subject"), preview && h("span", { class: "p" }, teaser(preview))),
      h("time", {}, when(mail.received_at))),
    open && (full?.failed ? h("p", { class: "note", role: "alert" }, full.failed) : full ? message(full) : h("div", { class: "mail", role: "status", "aria-label": "Loading" }, h("div", { class: "wait" }), h("div", { class: "wait" }))));
}
function draw(focus) {
  if (state.single) { const mail = state.list[0]; return show(h("header", { class: "top" }, h("h1", {}, mail.subject || "No subject")), message(mail)); }
  if (!state.list.length) return show(h("p", { class: "note" }, "No messages."));
  const unread = state.list.filter(fresh).length;
  show(h("header", { class: "top" }, h("div", {}, h("h1", {}, state.title), h("span", { class: "muted" }, [state.total > state.list.length ? `${state.list.length} of ${state.total}` : `${state.list.length} message${state.list.length === 1 ? "" : "s"}`, state.more && "more exist", unread && `${unread} unread`].filter(Boolean).join(", ")))),
    ...state.list.slice(0, state.shown).map(row),
    state.list.length > state.shown ? showMore(() => { state.shown += 50; draw(); }) : "");
  focusOn(focus);
}
start({
  name: "mail",
  input: (args) => { state.args = args; },
  result: (answer) => {
    const data = source.read(answer);
    state.list = data.emails || [data]; state.single = !data.emails; state.total = data.total; state.more = data.has_more && !(data.total > state.list.length);
    const thread = state.list.length > 1 && state.list.every((m) => m.body_text !== undefined && m.thread_id === state.list[0].thread_id);
    state.title = data.title ? data.title : thread ? state.list[0].subject || "Conversation" : "Messages";
    if (thread) state.open = state.list[0].id; // newest first
    draw();
  },
  redraw: () => { if (state.title) draw(); },
});
