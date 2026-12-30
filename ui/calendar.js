/** The text without the marker that tells the model it comes from outside. */
const bare = (text) => /^<email:(\w+) trust="external">([\s\S]*)<\/email:\1>$/.exec(text || "")?.[2] ?? text ?? "";
const person = (text) => { const m = /^(<email:name trust="external">[\s\S]*<\/email:name>)( <[^<>]*>)?$/.exec(text || ""); return m ? bare(m[1]) + (m[2] || "") : text || ""; };
/** Windows zone names, without "Standard Time", with the IANA zone that Unicode CLDR gives for each. The browser knows only the latter. */
const WINDOWS = new Map([
  "Afghanistan=Asia/Kabul;Alaskan=America/Anchorage;Alberta=America/Edmonton;Aleutian=America/Adak;Altai=Asia/Barnaul;Arab=Asia/Riyadh;Arabian=Asia/Dubai;Arabic=Asia/Baghdad",
  "Argentina=America/Buenos_Aires;Astrakhan=Europe/Astrakhan;Atlantic=America/Halifax;AUS Central=Australia/Darwin;Aus Central W.=Australia/Eucla;AUS Eastern=Australia/Sydney",
  "Azerbaijan=Asia/Baku;Azores=Atlantic/Azores;Bahia=America/Bahia;Bangladesh=Asia/Dhaka;Belarus=Europe/Minsk;Bougainville=Pacific/Bougainville",
  "British Columbia=America/Vancouver;Canada Central=America/Regina;Cape Verde=Atlantic/Cape_Verde;Caucasus=Asia/Yerevan;Cen. Australia=Australia/Adelaide",
  "Central America=America/Guatemala;Central Asia=Asia/Bishkek;Central Brazilian=America/Cuiaba;Central Europe=Europe/Budapest;Central European=Europe/Warsaw",
  "Central Pacific=Pacific/Guadalcanal;Central=America/Chicago;Central Standard Time (Mexico)=America/Mexico_City;Chatham Islands=Pacific/Chatham;China=Asia/Shanghai",
  "Cuba=America/Havana;Dateline=Etc/GMT+12;E. Africa=Africa/Nairobi;E. Australia=Australia/Brisbane;E. Europe=Europe/Chisinau;E. South America=America/Sao_Paulo",
  "Easter Island=Pacific/Easter;Eastern=America/New_York;Eastern Standard Time (Mexico)=America/Cancun;Egypt=Africa/Cairo;Ekaterinburg=Asia/Yekaterinburg;Fiji=Pacific/Fiji",
  "FLE=Europe/Kiev;Georgian=Asia/Tbilisi;GMT=Europe/London;Greenland=America/Godthab;Greenwich=Atlantic/Reykjavik;GTB=Europe/Bucharest;Haiti=America/Port-au-Prince",
  "Hawaiian=Pacific/Honolulu;India=Asia/Calcutta;Iran=Asia/Tehran;Israel=Asia/Jerusalem;Jordan=Asia/Amman;Kaliningrad=Europe/Kaliningrad;Korea=Asia/Seoul;Libya=Africa/Tripoli",
  "Line Islands=Pacific/Kiritimati;Lord Howe=Australia/Lord_Howe;Magadan=Asia/Magadan;Magallanes=America/Punta_Arenas;Manitoba=America/Winnipeg;Marquesas=Pacific/Marquesas",
  "Mauritius=Indian/Mauritius;Middle East=Asia/Beirut;Montevideo=America/Montevideo;Morocco=Africa/Casablanca;Mountain=America/Denver",
  "Mountain Standard Time (Mexico)=America/Mazatlan;Myanmar=Asia/Rangoon;N. Central Asia=Asia/Novosibirsk;Namibia=Africa/Windhoek;Nepal=Asia/Katmandu",
  "New Zealand=Pacific/Auckland;Newfoundland=America/St_Johns;Norfolk=Pacific/Norfolk;North Asia East=Asia/Irkutsk;North Asia=Asia/Krasnoyarsk;North Korea=Asia/Pyongyang",
  "Omsk=Asia/Omsk;Pacific SA=America/Santiago;Pacific=America/Los_Angeles;Pacific Standard Time (Mexico)=America/Tijuana;Pakistan=Asia/Karachi;Paraguay=America/Asuncion",
  "Qyzylorda=Asia/Qyzylorda;Romance=Europe/Paris;Russia Time Zone 10=Asia/Srednekolymsk;Russia Time Zone 11=Asia/Kamchatka;Russia Time Zone 3=Europe/Samara",
  "Russian=Europe/Moscow;SA Eastern=America/Cayenne;SA Pacific=America/Bogota;SA Western=America/La_Paz;Saint Pierre=America/Miquelon;Sakhalin=Asia/Sakhalin",
  "Samoa=Pacific/Apia;Sao Tome=Africa/Sao_Tome;Saratov=Europe/Saratov;SE Asia=Asia/Bangkok;Singapore=Asia/Singapore;South Africa=Africa/Johannesburg;South Sudan=Africa/Juba",
  "Sri Lanka=Asia/Colombo;Sudan=Africa/Khartoum;Syria=Asia/Damascus;Taipei=Asia/Taipei;Tasmania=Australia/Hobart;Tocantins=America/Araguaina;Tokyo=Asia/Tokyo;Tomsk=Asia/Tomsk",
  "Tonga=Pacific/Tongatapu;Transbaikal=Asia/Chita;Turkey=Europe/Istanbul;Turks And Caicos=America/Grand_Turk;Ulaanbaatar=Asia/Ulaanbaatar;US Eastern=America/Indianapolis",
  "US Mountain=America/Phoenix;UTC=Etc/UTC;UTC+12=Etc/GMT-12;UTC+13=Etc/GMT-13;UTC-02=Etc/GMT+2;UTC-08=Etc/GMT+8;UTC-09=Etc/GMT+9;UTC-11=Etc/GMT+11;Venezuela=America/Caracas",
  "Vladivostok=Asia/Vladivostok;Volgograd=Europe/Volgograd;W. Australia=Australia/Perth;W. Central Africa=Africa/Lagos;W. Europe=Europe/Berlin;W. Mongolia=Asia/Hovd",
  "West Asia=Asia/Tashkent;West Bank=Asia/Hebron;West Pacific=Pacific/Port_Moresby;Yakutsk=Asia/Yakutsk;Yukon=America/Whitehorse",
].join(";").split(";").map((pair) => pair.split("=")).map(([name, iana]) => [name.toLowerCase(), iana]));
const iana = (name) => WINDOWS.get(name.trim().toLowerCase().replace(/ standard time$/, "")) || name;
/** Graph gives a time and, apart from it, a zone. */
const time365 = (value, allDay) => { const text = value?.dateTime || ""; return allDay ? text.slice(0, 10) : /^(UTC|Etc\/(UTC|GMT))$/i.test(value?.timeZone || "") ? text.replace(/(\.\d{3})\d*$/, "$1") + "Z" : value?.timeZone ? zoned(text, iana(value.timeZone)) : text; };
const event365 = (e) => ({
  summary: bare(e.subject), start: time365(e.start, e.isAllDay), end: time365(e.end, e.isAllDay), all_day: e.isAllDay, location: bare(e.location), organizer: person(e.organizer), suspicious: e.suspicious,
  // Two people can have one name, so the answer goes behind it here.
  attendees: (e.attendees || []).map((a) => {
    const name = bare(a?.emailAddress?.name) || a?.emailAddress?.address, answer = a?.status?.response;
    return name && name + (ANSWERS[answer === "tentativelyAccepted" ? "tentative" : answer] || "");
  }).filter(Boolean),
  status: e.isCancelled ? "cancelled" : { tentativelyAccepted: "tentative", notResponded: "unanswered", declined: "declined" }[e.responseStatus?.response],
  reminders: Number.isInteger(e.reminderMinutesBeforeStart) ? [e.reminderMinutesBeforeStart] : [],
  // The meeting link first: the text after it is the sender's and can hold many links.
  description: [e.onlineMeeting?.joinUrl || e.onlineMeetingUrl, bare(e.body?.content ?? e.preview)].filter(Boolean).join("\n\n"),
});
const source = (data) => ({ events: (data.items || [data]).map(event365), more: data.complete === false });
/** The zone of a start or end without an offset: this server reads them as UTC, whatever `time_zone` says. */
const boundsZone = () => "UTC";
const DAY = 86400000, HOUR = 44, FIRST_PAGE = 30;
const state = { args: {}, events: null, mode: "agenda", page: 0, days: FIRST_PAGE, open: null };
const fmt = (options) => new Intl.DateTimeFormat(host.locale, options);
const zone = () => host.timeZone;
const keyOf = (date) => new Intl.DateTimeFormat("en-CA", { timeZone: zone(), year: "numeric", month: "2-digit", day: "2-digit" }).format(date);
const dayDate = (key) => new Date(key + "T12:00:00Z");
const addDays = (key, n) => new Date(dayDate(key).getTime() + n * DAY).toISOString().slice(0, 10);
const label = (key, options) => fmt({ timeZone: "UTC", ...options }).format(dayDate(key));
const isDay = (text) => /^\d{4}-\d\d-\d\d$/.test(text || "");
const clock = (date) => fmt({ timeZone: zone(), hour: "numeric", minute: "2-digit" }).format(date);
function minutes(date) {
  const parts = new Intl.DateTimeFormat("en-GB", { timeZone: zone(), hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).formatToParts(date);
  const get = (type) => Number(parts.find((p) => p.type === type).value);
  return get("hour") * 60 + get("minute");
}
/** The moment at which clocks in the zone show this time; the text itself for a zone the browser does not know. */
function zoned(text, timeZone) {
  try {
    const wall = Date.parse(text.slice(0, 19) + "Z"), format = new Intl.DateTimeFormat("sv-SE", { timeZone, dateStyle: "short", timeStyle: "medium" });
    const ahead = (at) => Date.parse(format.format(at).replace(" ", "T") + "Z") - at;
    // The clocks may change on this day: the first of two equal times, and the first time after a jump.
    const either = [wall - ahead(wall - DAY), wall - ahead(wall + DAY)];
    return new Date(either.sort((a, b) => a - b).find((at) => at + ahead(at) === wall) ?? either[1]).toISOString();
  } catch { return text; }
}
/** The first and last day that were asked for, when the request names them, in the zone of the reader. */
function asked() {
  const at = (text, back) => {
    const named = boundsZone();
    text = (text || "").trim().replace(/^(\S+) (?=\d)/, "$1T");
    if (named && /^\d{4}-\d\d-\d\d(T\d\d:\d\d(:\d\d(\.\d+)?)?)?$/.test(text)) text = zoned((text + (isDay(text) ? "T00:00:00" : ":00")).slice(0, 19), named);
    if (isDay(text)) return addDays(text, -back);
    const date = new Date(text || NaN);
    return isNaN(date) ? null : keyOf(new Date(date - back));
  };
  const from = at(state.args.start, 0) || "0000", to = at(state.args.end, 1) || "9999";
  return from <= to ? [from, to] : ["0000", "9999"];
}
/** One entry per event and day, within the days asked for. `null` days mean that the time is not readable. */
function place(event, id, [min, max]) {
  const base = { event, id };
  if (event.all_day || isDay(event.start)) {
    if (!isDay(event.start)) return [{ ...base, day: null }];
    const last = isDay(event.end) && event.end > event.start ? addDays(event.end, -1) : event.start;
    const out = [];
    for (let day = event.start > min ? event.start : min; day <= last && day <= max && out.length < 370; day = addDays(day, 1)) out.push({ ...base, day, allDay: true });
    return out;
  }
  const from = /[zZ]|[+-]\d\d:\d\d$/.test(event.start || "") ? new Date(event.start) : new Date(NaN);
  if (isNaN(from)) return [{ ...base, day: null }];
  let to = new Date(event.end || event.start);
  if (isNaN(to) || to < from) to = from;
  const out = [], firstDay = keyOf(from), lastDay = keyOf(to > from ? new Date(to - 1) : to);
  for (let day = firstDay > min ? firstDay : min; day <= lastDay && day <= max && out.length < 370; day = addDays(day, 1)) {
    const a = day === firstDay ? minutes(from) : 0, z = day === lastDay ? minutes(to) || (to > from ? 1440 : 0) : 1440;
    out.push({ ...base, day, a, z: Math.max(z, a), from, to, last: day === lastDay, allDay: a === 0 && z === 1440 });
  }
  return out;
}
const STATUS = { cancelled: "Cancelled", tentative: "Tentative", declined: "Declined", unanswered: "Not answered" };
const kind = (e) => [Object.hasOwn(STATUS, e.status?.toLowerCase()) && e.status.toLowerCase(), e.transparency?.toUpperCase() === "TRANSPARENT" && "free"].filter(Boolean).join(" ");
const told = (e) => { const text = [STATUS[e.status?.toLowerCase()], e.transparency?.toUpperCase() === "TRANSPARENT" && "Free"].filter(Boolean).join(", "); return text && spoken(", " + text); };
const title = (e) => e.summary || "No title";
const ANSWERS = { accepted: " (accepted)", declined: " (declined)", tentative: " (maybe)", delegated: " (sends somebody else)" };
const mailbox = (text) => String(text).replace(/^mailto:/i, "");
function when(item) {
  if (item.day === null) {
    const raw = /^(\d{4})-?(\d\d)-?(\d\d)T(\d\d):?(\d\d)/.exec(item.event.start || "");
    return raw ? `${raw[1]}-${raw[2]}-${raw[3]} ${raw[4]}:${raw[5]}` : item.event.start || "No time";
  }
  if (item.allDay) return "All day";
  const starts = keyOf(item.from) === item.day;
  if (starts && item.to.getTime() === item.from.getTime()) return clock(item.from);
  if (!starts) return `until ${clock(item.to)}`;
  return item.last ? `${clock(item.from)} – ${clock(item.to)}` : `from ${clock(item.from)}`;
}
function links(event) {
  const found = new Map();
  // A longer word is no address, and cutting its end would take long.
  for (const word of `${event.location || ""} ${event.description || ""}`.split(/[\s<>"'()]+/).filter((w) => w.startsWith("https:") && w.length < 2000)) {
    const url = webLink(word.replace(/[.,;:]+$/, ""));
    if (url && !found.has(url.href)) found.set(url.href, url);
  }
  return [...found.values()].slice(0, 3);
}
/** "1 day and 2 hours before"; for a whole day the hour of the clock. */
function reminder(minutes, allDay) {
  const count = (n, unit) => `${n} ${unit}${n === 1 ? "" : "s"}`;
  if (allDay) {
    const days = Math.ceil(minutes / 1440), at = "at " + fmt({ timeZone: "UTC", hour: "numeric", minute: "2-digit" }).format(new Date(Date.UTC(2026, 0, 1, 0, days * 1440 - minutes)));
    return `${at} ${days === 0 ? "on the day" : days === 1 ? "the day before" : days > 0 ? count(days, "day") + " before" : count(-days, "day") + " later"}`;
  }
  if (minutes === 0) return "at the start";
  const all = Math.abs(minutes), parts = [[Math.floor(all / 1440), "day"], [Math.floor(all / 60) % 24, "hour"], [all % 60, "minute"]].filter(([n]) => n).map(([n, unit]) => count(n, unit));
  return `${parts.length > 1 ? parts.slice(0, -1).join(", ") + " and " + parts.at(-1) : parts[0]} ${minutes > 0 ? "before" : "after the start"}`;
}
const reminders = (event) => (event.reminders || []).map((minutes) => reminder(minutes, event.all_day)).join("; ");
const bell = (event) => event.reminders?.length > 0 && [h("svg:svg", { class: "bell", viewBox: "0 0 16 16", "aria-hidden": "true" }, h("svg:path", { d: "M8 1.8a4 4 0 0 0-4 4c0 3.2-1.4 4.4-1.4 5.6h10.8c0-1.2-1.4-2.4-1.4-5.6a4 4 0 0 0-4-4zM6.4 13.4a1.7 1.7 0 0 0 3.2 0" })), spoken(", with a reminder")];
function details(event) {
  const row = (name, value) => value && [h("dt", {}, name), h("dd", {}, value)];
  const notes = { ...STATUS, confirmed: "Confirmed" }[event.status?.toLowerCase()];
  const urls = host.canOpenLinks ? links(event) : [];
  return h("div", { class: "more" },
    event.suspicious && h("p", { class: "warn" }, "This event contains text that tries to give an AI assistant orders or to look like something else."),
    h("dl", {}, row("Calendar", event.calendar), row("Place", event.location), row("Organizer", event.organizer && mailbox(event.organizer)),
      row("Invited", event.attendees?.length > 0 && event.attendees.map((who) => mailbox(who) + (ANSWERS[event.attendee_answers?.[who]] || "")).join(", ")), row("Status", notes), row(event.reminders?.length > 1 ? "Reminders" : "Reminder", event.reminders_unknown ? "Could not be read" : reminders(event)), row("Time zone", event.timezone)),
    event.description && h("div", {}, event.description.length > 1200 ? event.description.slice(0, 1200) + "…" : event.description),
    urls.length > 0 && h("p", { class: "nav", style: { "flex-wrap": "wrap", margin: "10px 0 0" } }, urls.map((url) => h("button", { class: "btn", onclick: () => openLink(url) }, "Open " + url.hostname))));
}
function row(item) {
  const { event } = item, key = item.id + "/" + item.day, open = state.open === key;
  return [h("button", { class: "ev " + kind(event), "aria-expanded": String(open), "data-key": key, onclick: () => { state.open = open ? null : key; draw(key); } },
    h("span", { class: "t" }, when(item)),
    h("span", { class: "n" }, h("strong", {}, title(event), bell(event)), told(event), event.suspicious && !open && h("span", { class: "warn small" }, "Suspicious text"), event.location && h("small", {}, webLink(event.location)?.hostname || event.location))),
    open && details(event)];
}
const unclear = (items) => items.length > 0 && h("section", { class: "day" }, h("div", { class: "date" }, h("span", {}, "Time unclear")), h("div", {}, items.map(row)));
function agenda(byDay, unknown) {
  const today = keyOf(new Date()), days = [...byDay.keys()].sort();
  return [days.slice(0, state.days).map((day) => h("section", { class: "day" + (day === today ? " today" : ""), "aria-label": label(day, { dateStyle: "full" }) },
      h("div", { class: "date" }, h("span", {}, label(day, { weekday: "short" })), h("b", {}, label(day, { day: "numeric" })), h("span", {}, label(day, { month: "short" }))),
      h("div", {}, byDay.get(day).map(row)))),
    days.length > state.days && showMore(() => { state.days += FIRST_PAGE; draw(); }, `Show ${Math.min(FIRST_PAGE, days.length - state.days)} more days`), unclear(unknown)];
}
/** Side-by-side columns for events that overlap. */
function columns(items) {
  const sorted = [...items].sort((x, y) => x.a - y.a || y.z - x.z);
  let group = [], end = -1;
  const close = () => { const n = Math.max(0, ...group.map((i) => i.col + 1)); for (const i of group) i.of = n; group = []; };
  for (const item of sorted) {
    const z = Math.max(item.z, item.a + 25);
    if (item.a >= end) { close(); end = -1; }
    const used = new Set(group.filter((i) => Math.max(i.z, i.a + 25) > item.a).map((i) => i.col));
    item.col = 0; while (used.has(item.col)) item.col++;
    group.push(item); end = Math.max(end, z);
  }
  close();
  return sorted;
}
const span = () => (document.documentElement.clientWidth < 480 ? 1 : document.documentElement.clientWidth < 720 ? 3 : 7);
function firstDay(byDay) {
  const days = [...byDay.keys()].sort(), today = keyOf(new Date());
  return days.find((d) => d >= today) || days[0] || today;
}
function week(byDay) {
  const n = span(), from = addDays(firstDay(byDay), state.page * n), today = keyOf(new Date());
  const days = Array.from({ length: n }, (_, i) => addDays(from, i)), cols = `44px repeat(${n}, minmax(0, 1fr))`;
  const pick = (item) => { state.mode = "agenda"; state.days = Infinity; state.open = item.id + "/" + item.day; draw(state.open); };
  const block = (item, style) => h("button", { class: "block " + kind(item.event), style, title: `${title(item.event)}, ${when(item)}${item.event.suspicious ? ", suspicious text" : ""}`, onclick: () => pick(item) }, item.event.suspicious ? h("span", {}, h("span", { class: "warn small", "aria-hidden": "true" }, "!"), " " + title(item.event), bell(item.event)) : h("span", {}, title(item.event), bell(item.event)), told(item.event), item.event.suspicious && spoken(", suspicious text"), style && item.z - item.a >= 50 && h("div", { class: "muted" }, when(item)));
  const scroll = h("div", { class: "scroll", tabindex: "0", role: "region", "aria-label": "Hours of the day" }, h("div", { class: "grid", style: { "grid-template-columns": cols, border: "0" } },
    h("div", {}, Array.from({ length: 24 }, (_, i) => h("div", { class: "hour" }, h("span", {}, fmt({ timeZone: "UTC", hour: "numeric" }).format(new Date(Date.UTC(2026, 0, 1, i))))))),
    days.map((day) => h("div", { class: "col" }, columns((byDay.get(day) || []).filter((i) => !i.allDay)).map((item) => block(item, {
      top: (item.a / 60) * HOUR + "px", height: Math.max(20, ((item.z - item.a) / 60) * HOUR - 2) + "px", left: `calc(${(item.col / item.of) * 100}% + 1px)`, width: `calc(${100 / item.of}% - 3px)` })),
      day === today && h("div", { class: "nowline", style: { top: (minutes(new Date()) / 60) * HOUR + "px" } })))));
  const early = Math.min(8 * 60, ...days.flatMap((d) => (byDay.get(d) || []).filter((i) => !i.allDay && keyOf(i.from) === d).map((i) => i.a)));
  const old = app.querySelector(".scroll"), top = old && state.from === from ? old.scrollTop : Math.max(0, (early / 60) * HOUR - 12);
  state.from = from;
  requestAnimationFrame(() => { scroll.scrollTop = top; });
  const all = [...byDay.keys()].sort();
  return { from, to: days[n - 1], back: all.some((d) => d < from), next: all.some((d) => d > days[n - 1]), nodes: [h("div", { class: "grid", style: { "grid-template-columns": cols } }, h("div", {}),
    days.map((day) => h("div", { class: "gh" + (day === today ? " today" : "") }, label(day, { weekday: "short" }) + " ", h("b", {}, label(day, { day: "numeric" })))), h("div", {}),
    days.map((day) => h("div", { class: "ad" }, (byDay.get(day) || []).filter((i) => i.allDay).map((item) => block(item))))), scroll] };
}
const range = (a, z) => fmt({ timeZone: "UTC", day: "numeric", month: "short", year: "numeric" }).formatRange(dayDate(a), dayDate(z));
function draw(focus) {
  if (!state.events) return;
  const byDay = new Map(), unknown = [];
  for (const item of state.items) {
    if (item.day === null) unknown.push(item);
    else byDay.has(item.day) ? byDay.get(item.day).push(item) : byDay.set(item.day, [item]);
  }
  for (const list of byDay.values()) list.sort((x, y) => (y.allDay ? 1 : 0) - (x.allDay ? 1 : 0) || x.a - y.a);
  const days = [...byDay.keys()].sort(), count = state.events.length, busy = state.busy;
  if (!count) return show(h("p", { class: "note" }, state.more ? "Nothing in this part of the answer; there is more." : busy ? "Free the whole time." : state.args.query ? "No matching events in this period." : "No events in this period."));
  const grid = state.mode === "week" && days.length ? week(byDay) : null;
  const heading = grid ? range(grid.from, grid.to) : days.length ? range(days[0], days[days.length - 1]) : "Events";
  const mode = (id, text) => h("button", { "aria-pressed": String(state.mode === id), "data-key": id, onclick: () => { state.mode = id; state.page = 0; state.open = null; draw(id); } }, text);
  const turn = (step, text, sign, on) => h("button", { class: "btn", "aria-label": text, "data-key": text, disabled: !on, onclick: () => { state.page += step; draw(text); } }, sign);
  show(h("header", { class: "top" }, h("div", {}, h("h1", {}, heading), h("span", { class: "muted" }, `${count} ${busy ? "busy time" : "event"}${count === 1 ? "" : "s"}${state.more ? ", more exist" : ""}`)),
    h("div", { class: "nav" }, grid && [turn(-1, "Earlier", "‹", grid.back), turn(1, "Later", "›", grid.next)],
      h("div", { class: "seg", role: "group", "aria-label": "View" }, mode("agenda", "List"), mode("week", "Calendar")))),
    ...(grid ? [...grid.nodes, unclear(unknown) || ""] : agenda(byDay, unknown).flat().filter(Boolean)));
  focusOn(focus);
}
const lay = () => {
  const days = asked(), all = ["0000", "9999"];
  state.items = state.events.flatMap((event, id) => { const inside = place(event, id, days); return inside.length ? inside : place(event, id, all); });
};
let width = span();
addEventListener("resize", () => { if (state.mode === "week" && span() !== width) { width = span(); state.page = 0; draw(); } });
start({
  name: "calendar",
  input: (args) => { state.args = args; },
  result: (answer) => { const data = source(answer); state.busy = Array.isArray(data.intervals); state.more = data.more; state.events = data.events || data.intervals || (data.event ? [data.event] : []); lay(); draw(); },
  redraw: () => { if (state.events) { lay(); draw(); } },
});
