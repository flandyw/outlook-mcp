import { test } from "node:test";
import assert from "node:assert/strict";
import { readFile, access } from "node:fs/promises";
import { launchChromium } from "./chromium.mjs";
import { Outlook } from "../dist/outlook.js";
import { Calendar } from "../dist/calendar.js";
import { MailboxService, calendarViewRequest, decodeId, encodeId, eventFrom, eventIdPattern, folderRequest, inboxFingerprintRequest, isServiceFormatError,
  mailFrom, mailIdPattern, parseCalendarView, parseFolder, parseInbox, parseSearch, timeZoneFrom, tokenExpiry, tokenFrom } from "../dist/owa-api.js";

const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const jwt = (minutes, n = 0) => "Bearer " + b64({ alg: "none" }) + "." + b64({ exp: Math.floor(Date.now() / 1000) + minutes * 60, n }) + ".sig";
const json = (body, status = 200) => new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
const success = extra => ({ ResponseClass: "Success", ResponseCode: "NoError", ...extra });
const answer = items => ({ Body: { ResponseMessages: { Items: items } } });
const message = (id, name, subject, received, extra = {}) => ({ __type: "Message:#Exchange", ItemId: { Id: id },
  From: { Mailbox: { Name: name, EmailAddress: name.toLowerCase() + "@example.com" } }, Subject: subject, DateTimeReceived: received, ...extra });
const folder = (items, last = true) => answer([success({ RootFolder: { Items: items, IncludesLastItemInRange: last } })]);
const zone = "AUS Eastern Standard Time";

test("reads tokens, expiry and time zone only from well-formed requests", () => {
  const authorization = jwt(60);
  assert.deepEqual(tokenFrom({ authorization, "x-anchormailbox": "PUID:1@t" }), { authorization, anchor: "PUID:1@t", expiresAt: tokenExpiry(authorization) });
  for (const authorization of [undefined, "", "MSAuth1.0 usertoken=x", "Bearer not a jwt", "Bearer a.b.c d"]) assert.equal(tokenFrom({ authorization }), undefined);
  assert.equal(tokenExpiry("Bearer a.%%%.c"), 0, "unreadable claims count as expired");
  const header = { Header: { TimeZoneContext: { __type: "TimeZoneContext:#Exchange", TimeZoneDefinition: { __type: "T", Id: zone } } } };
  assert.equal(timeZoneFrom(JSON.stringify(header)), zone);
  assert.equal(timeZoneFrom(null, encodeURIComponent(JSON.stringify(header))), zone);
  assert.equal(timeZoneFrom(null, "%E0%A4%A"), undefined);
  assert.equal(timeZoneFrom('{"TimeZoneDefinition":{"Id":"<script>"}}'), undefined);
});

test("mail and event IDs round-trip Exchange ids and reject anything else", () => {
  const exchange = "AAkALgAAAAAAHYQDEapmEc2byACqAC/EWg0ADwCvQr+/k0iBdxi0SbgYbwAIfd69/wAA";
  const id = encodeId("ow2.", exchange);
  assert.match(id, mailIdPattern);
  assert.equal(decodeId(id, mailIdPattern), exchange);
  assert.equal(decodeId(encodeId("ev2.", exchange), eventIdPattern), exchange);
  assert.equal(decodeId(id, eventIdPattern), undefined, "a mail ID is not an event ID");
  assert.equal(decodeId("ow2." + Buffer.from("not an id!").toString("base64url"), mailIdPattern), undefined);
  assert.equal(decodeId("ow1.abcdefgh", mailIdPattern), undefined);
});

test("folder listing asks for newest mail, Focused and Other, and maps rows", () => {
  const request = folderRequest("inbox", 20, true);
  assert.deepEqual(request.ParentFolderIds, [{ __type: "DistinguishedFolderId:#Exchange", Id: "inbox" }]);
  assert.equal(request.Paging.MaxEntriesReturned, 20);
  assert.equal(request.FocusedViewFilter, -1);
  assert.equal(request.ViewFilter, "Unread");
  assert.equal(folderRequest("sentitems", 5).ViewFilter, "All");
  assert.equal(request.SortOrder[0].Path.FieldURI, "DateTimeReceived");
  const body = folder([
    message("AAA111==", "Ada", "Hi", "2026-12-03T12:41:00+11:00", { IsRead: false, HasAttachments: true, Preview: "  Hello\r\n there " }),
    { ItemId: { Id: "BBB222==" }, Sender: { Mailbox: { EmailAddress: "bot@example.com" } }, DateTimeReceived: "not a date", IsRead: true },
    { Subject: "no id" },
  ], false);
  const { messages, more } = parseFolder(body);
  assert.equal(more, true);
  assert.deepEqual(messages, [
    { message_id: encodeId("ow2.", "AAA111=="), sender: "Ada", subject: "Hi", received_at: "2026-12-03T01:41:00.000Z", has_attachments: true, snippet: "Hello there", unread: true },
    { message_id: encodeId("ow2.", "BBB222=="), sender: "bot@example.com", subject: "", received_at: null, has_attachments: false, snippet: "", unread: false },
  ]);
  assert.deepEqual(parseInbox(body), messages.map(({ sender, subject, received_at }) => ({ sender, subject, received_at })));
  const fingerprint = inboxFingerprintRequest(20);
  assert.deepEqual(fingerprint.ItemShape.AdditionalProperties.map(field => field.FieldURI), ["Subject", "From", "Sender", "DateTimeReceived"]);
  assert.deepEqual({ ...fingerprint, ItemShape: request.ItemShape }, folderRequest("inbox", 20));
  for (const bad of [null, {}, answer([{ ResponseClass: "Error" }]), answer([success({ RootFolder: {} })])]) {
    assert.throws(() => parseFolder(bad), error => error.code === "UI_CHANGED" && isServiceFormatError(error));
  }
});

test("search results are deduplicated and an unexpected answer is a format error", () => {
  const source = (id, subject) => ({ Source: { ItemId: { Id: id }, Subject: subject, From: { EmailAddress: { Name: "Emily", Address: "e@example.com" } },
    DateTimeReceived: "2026-12-02T01:21:17.7143678Z", IsRead: false, HasAttachments: false, Preview: "Hi Andy" } });
  const body = { EntitySets: [{ ResultSets: [{ Results: [source("X1==", "One"), source("X1==", "One again"), source("X2==", "Two")] }] }] };
  assert.deepEqual(parseSearch(body).map(m => [m.subject, m.sender, m.received_at, m.unread]),
    [["One", "Emily", "2026-12-02T01:21:17.714Z", true], ["Two", "Emily", "2026-12-02T01:21:17.714Z", true]]);
  assert.deepEqual(parseSearch({ EntitySets: [{ ResultSets: [{ Total: 0 }] }] }), []);
  assert.throws(() => parseSearch({ error: "x" }), isServiceFormatError);
});

test("a read lists recipients and non-inline attachments and bounds the body", () => {
  const item = message("AAA111==", "Ada", "Report", "2026-12-03T01:00:00Z", {
    ToRecipients: [{ Name: "Bo", EmailAddress: "bo@example.com" }, { EmailAddress: "cy@example.com" }], CcRecipients: [],
    Body: { BodyType: "Text", Value: "# Hello\r\n[cid:image001.jpg@01DD]\r\nSee <https://example.com>\r\n\r\n\r\n\r\nBye" },
    Attachments: [
      { __type: "FileAttachment:#Exchange", Name: "report.pdf", Size: 1200, ContentType: "application/pdf", AttachmentId: { Id: "att1" } },
      { __type: "FileAttachment:#Exchange", Name: "logo.png", Size: 10, ContentType: "image/png", IsInline: true, AttachmentId: { Id: "att2" } },
      { __type: "ReferenceAttachment:#Exchange", Name: "Plan.docx", AttachmentId: { Id: "att3" } },
      { __type: "ItemAttachment:#Exchange", Name: "Fwd", Size: 50, AttachmentId: { Id: "att4" } },
    ] });
  const mail = mailFrom(item, "ow2.x", 12000);
  assert.equal(mail.to, "Bo <bo@example.com>; cy@example.com");
  assert.equal(mail.cc, null);
  assert.deepEqual(mail.attachment_names, ["report.pdf", "Plan.docx", "Fwd"]);
  assert.deepEqual(mail.attachments.map(a => [a.index, a.type, a.size_bytes]), [[0, "application/pdf", 1200], [1, "Cloud link", null], [2, "Outlook item", 50]]);
  assert.equal(mail.body_markdown, "\\# Hello\n(image)\nSee \\<https://example.com\\>\n\nBye", "Markdown is neutralised as for rendered reads");
  const short = mailFrom(item, "ow2.x", 5);
  assert.equal(short.truncated, true);
  assert.equal(short.body_markdown, "\\# He");
});

test("calendar view is requested in local dates and events keep their mailbox offset", () => {
  assert.deepEqual([calendarViewRequest("2026-12-01", "2026-12-02").RangeStart, calendarViewRequest("2026-12-01", "2026-12-02").RangeEnd],
    ["2026-12-01T00:00:00.000", "2026-12-02T00:00:00.000"]);
  const body = { Body: { ResponseClass: "Success", Items: [
    { ItemId: { Id: "EVENT1AAAAAAAA==" }, Subject: "Clarinet", Start: "2026-12-01T13:00:00+11:00", End: "2026-12-01T13:45:00+11:00",
      IsAllDayEvent: false, Location: { DisplayName: "No location provided" } },
    { ItemId: { Id: "EVENT2AAAAAAAA==" }, Subject: "Day 2", Start: "2026-12-01T00:00:00+11:00", End: "2026-12-02T00:00:00+11:00", IsAllDayEvent: true,
      Location: { DisplayName: "S009" } },
    { ItemId: { Id: "E3==" }, Subject: "broken", Start: "soon" },
  ] } };
  const events = parseCalendarView(body);
  assert.deepEqual(events.map(e => [e.title, e.date, e.all_day, e.location]), [["Clarinet", "2026-12-01", false, null], ["Day 2", "2026-12-01", true, "S009"]]);
  const details = eventFrom({ ...body.Body.Items[0], CalendarItemType: "Occurrence",
    RequiredAttendees: [{ Mailbox: { Name: "Ms Lee" }, ResponseType: "Accept" }], OptionalAttendees: [{ Mailbox: { EmailAddress: "x@y" }, ResponseType: "Unknown" }],
    Body: { Value: "Activity: Lessons" } }, "ev2.x");
  assert.equal(details.when, "Tue 1 Dec 2026, 1:00 pm – 1:45 pm");
  assert.equal(details.recurrence, "Recurring event");
  assert.deepEqual(details.attendees, [{ name: "Ms Lee", response: "Accepted" }, { name: "x@y", response: null }]);
  assert.equal(details.body_markdown, "Activity: Lessons");
  assert.equal(eventFrom(body.Body.Items[1], "ev2.y").when, "All day, Tue 1 Dec 2026");
  assert.equal(eventFrom({ ...body.Body.Items[1], End: "2026-12-03T00:00:00+11:00" }, "ev2.y").when, "All day, Tue 1 Dec 2026 – Wed 2 Dec 2026");
});

test("transport sends the session's token, retries once with a fresh one and classifies failures", async () => {
  const sessions = [{ authorization: jwt(60, 1), anchor: "PUID:1@t", origin: "https://outlook.cloud.microsoft", timeZone: zone, expiresAt: Date.now() + 3600_000 },
    { authorization: jwt(60, 2), origin: "https://outlook.cloud.microsoft", expiresAt: Date.now() + 3600_000 }];
  const rejected = [];
  let respond;
  const seen = [];
  const service = new MailboxService(async old => { if (old) rejected.push(old.authorization); return sessions[rejected.length] ?? sessions[1]; },
    async (url, init) => { seen.push({ url, headers: init.headers, body: JSON.parse(init.body) }); return respond(seen.length); });

  respond = () => json({ ok: 1 });
  assert.deepEqual(await service.service("FindItem", { x: 1 }), { ok: 1 });
  assert.equal(seen[0].url, "https://outlook.cloud.microsoft/owa/service.svc?action=FindItem&app=Mail");
  assert.equal(seen[0].headers.authorization, sessions[0].authorization);
  assert.equal(seen[0].headers["x-anchormailbox"], "PUID:1@t");
  assert.equal(seen[0].headers.action, "FindItem");
  assert.equal(seen[0].body.__type, "FindItemJsonRequest:#Exchange");
  assert.equal(seen[0].body.Header.TimeZoneContext.TimeZoneDefinition.Id, zone);
  assert.deepEqual(seen[0].body.Body, { x: 1 });

  await service.search({ Query: { QueryString: "q" } });
  assert.equal(seen[1].url, "https://outlook.cloud.microsoft/searchservice/api/v2/query");
  assert.equal(seen[1].body.TimeZone, zone);
  assert.deepEqual(seen[1].body.EntityRequests, [{ Query: { QueryString: "q" } }]);

  seen.length = 0;
  respond = n => n === 1 ? new Response("", { status: 401 }) : json({ ok: 2 });
  assert.deepEqual(await service.service("GetItem", {}), { ok: 2 });
  assert.deepEqual(rejected, [sessions[0].authorization], "a rejected token is handed back once");
  assert.equal(seen[1].headers.authorization, sessions[1].authorization);
  assert.equal(seen[1].headers["x-anchormailbox"], undefined);

  respond = () => new Response("", { status: 401 });
  await assert.rejects(service.service("GetItem", {}), error => error.code === "UI_CHANGED" && isServiceFormatError(error));
  respond = () => new Response("", { status: 503 });
  await assert.rejects(service.service("GetItem", {}), error => error.code === "NETWORK_ERROR" && !isServiceFormatError(error));
  respond = () => new Response("", { status: 400 });
  await assert.rejects(service.service("GetItem", {}), error => error.code === "UI_CHANGED" && isServiceFormatError(error));
  respond = () => new Response("<html>", { status: 200 });
  await assert.rejects(service.service("GetItem", {}), isServiceFormatError);
  respond = () => { throw new TypeError("fetch failed"); };
  await assert.rejects(service.service("GetItem", {}), { code: "NETWORK_ERROR" });
  const controller = new AbortController();
  controller.abort();
  respond = () => { throw new DOMException("aborted", "AbortError"); };
  await assert.rejects(service.service("GetItem", {}, controller.signal), { code: "CANCELLED" });
  const slow = new MailboxService(async () => sessions[0], (url, init) => new Promise((_, reject) =>
    init.signal.addEventListener("abort", () => reject(init.signal.reason))), 50);
  await assert.rejects(slow.service("GetItem", {}), { code: "TIMEOUT" });
});

/**
 * A fake Outlook tab: like Outlook's sign-in library it caches its access token in localStorage and only
 * takes a new one (the test's `next`) when the cache is empty, then calls its mailbox service with it.
 */
async function fakeOutlook(t, handlers) {
  const browser = await launchChromium();
  t.after(() => browser.close());
  const state = { next: jwt(60, 1), minted: 0, launches: 0, pageLoads: 0 };
  const calls = [];
  const launch = async () => {
    state.launches++;
    const context = await browser.newContext();
    await context.route("https://outlook.office.com/**", route => {
      const url = new URL(route.request().url());
      if (url.pathname === "/owa/service.svc") return route.fulfill({ contentType: "application/json", body: "{}" });
      state.pageLoads++;
      const header = encodeURIComponent(JSON.stringify({ Header: { TimeZoneContext: { TimeZoneDefinition: { Id: zone } } } }));
      return route.fulfill({ contentType: "text/html", body: `<input type="search" aria-label="Search">
        <script>
        const key = "msal.3|home|login.windows.net|accesstoken|client|tenant|outlook";
        let token = localStorage.getItem(key);
        if (!token) { token = ${JSON.stringify(state.next)}; localStorage.setItem(key, token); }
        fetch("/owa/service.svc?action=FindItem&app=Mail&n=0", { method: "POST",
          headers: { authorization: token, "x-anchormailbox": "PUID:1@tenant", "x-owa-urlpostdata": "${header}" } });
        </script>` });
    });
    return context;
  };
  const fetchImpl = async (url, init) => {
    const call = { url, authorization: init.headers.authorization, body: JSON.parse(init.body) };
    calls.push(call);
    const action = new URL(url).searchParams.get("action") ?? "search";
    const handler = handlers[action];
    if (!handler) return new Response("", { status: 400 });
    return handler(call);
  };
  const outlook = new Outlook(launch, { mailboxService: true, fetch: fetchImpl });
  return { outlook, state, calls };
}

test("reads mail through the service with the tab's token, which outlives the browser", async t => {
  const content = Buffer.from("%PDF-1.7 report body");
  let reject = false;
  const { outlook, state, calls } = await fakeOutlook(t, {
    FindItem: call => reject && call.authorization === state.first ? new Response("", { status: 401 })
      : json(folder([message("AAA111==", "Ada", "Hi " + call.body.Body.ParentFolderIds[0].Id, "2026-12-03T01:00:00Z", { IsRead: false })])),
    search: () => json({ EntitySets: [{ ResultSets: [{ Results: [{ Source: { ItemId: { Id: "AAA111==" }, Subject: "Found",
      From: { EmailAddress: { Name: "Ada" } }, DateTimeReceived: "2026-12-03T01:00:00Z" } }] }] }] }),
    GetItem: call => json(answer(call.body.Body.ItemIds.map(({ Id }) => Id === "AAA111=="
      ? success({ Items: [message(Id, "Ada", "Hi", "2026-12-03T01:00:00Z", { Body: { Value: "Body text" },
        Attachments: [{ __type: "FileAttachment:#Exchange", Name: "r.pdf", Size: content.length, AttachmentId: { Id: "att1" } }] })] })
      : { ResponseClass: "Error", ResponseCode: "ErrorItemNotFound" }))),
    GetAttachment: () => json(answer([success({ Attachments: [{ Content: content.toString("base64") }] })])),
  });
  state.first = state.next;

  const listed = await outlook.list("inbox", 10);
  assert.equal(listed.messages[0].subject, "Hi inbox");
  assert.equal(listed.messages[0].unread, true);
  assert.equal(calls[0].authorization, state.first, "uses the token the page sent");
  assert.equal(calls[0].body.Header.TimeZoneContext.TimeZoneDefinition.Id, zone, "and the page's time zone");
  assert.equal(state.launches, 1);

  await outlook["shutdownBrowser"]();
  const id = listed.messages[0].message_id;
  const [read, found, sent] = await Promise.all([outlook.read(id, 4), outlook.search("hi", 5), outlook.list("sentitems", 3)]);
  assert.equal(state.launches, 1, "a valid token needs no browser");
  assert.deepEqual([read.subject, read.body_markdown, read.truncated, read.attachment_names], ["Hi", "Body", true, ["r.pdf"]]);
  assert.equal(found.messages[0].subject, "Found");
  assert.equal(sent.messages[0].subject, "Hi sentitems");

  const missing = encodeId("ow2.", "GONE0000==");
  const batch = await outlook.readMails([id, missing]);
  assert.equal(batch.results[0].data.subject, "Hi");
  assert.equal(batch.results[1].error.code, "UNKNOWN_MESSAGE");
  await assert.rejects(outlook.read(missing), { code: "UNKNOWN_MESSAGE" });

  let saved;
  const download = await outlook.downloadAttachment(id, "R.PDF", 1024, async file => {
    saved = file.path;
    assert.equal(await readFile(file.path, "utf8"), content.toString());
    assert.equal(file.head.subarray(0, 4).toString(), "%PDF");
    return { ok: true };
  });
  assert.deepEqual(download, { message_id: id, name: "r.pdf", size_bytes: content.length, ok: true });
  await assert.rejects(access(saved), "the temporary file is removed");
  await assert.rejects(outlook.downloadAttachment(id, 0, 4, async () => ({})), { code: "ATTACHMENT_TOO_LARGE" });
  await assert.rejects(outlook.downloadAttachment(id, 3, 1024, async () => ({})), { code: "UNKNOWN_ATTACHMENT" });

  reject = true;
  state.next = jwt(60, 2);
  const again = await outlook.list("inbox", 1);
  assert.equal(again.messages[0].subject, "Hi inbox", "a rejected token is replaced from a reloaded tab and the call retried");
  assert.equal(calls.at(-1).authorization, state.next);
  assert.equal(outlook.status().auth, "signed_in");
});

test("refreshes a nearly expired token in the background without making the caller wait", async t => {
  const { outlook, state, calls } = await fakeOutlook(t, { FindItem: () => json(folder([])) });
  state.next = jwt(10, 1);
  const short = state.next;
  await outlook.list("inbox", 1);
  assert.equal(calls[0].authorization, short);
  state.next = jwt(60, 2);
  const loadsBefore = state.pageLoads;
  await outlook.list("inbox", 1);
  assert.equal(calls[1].authorization, short, "the caller is served with the current token");
  const deadline = Date.now() + 10_000;
  while (calls.at(-1).authorization !== state.next && Date.now() < deadline) {
    await new Promise(resolve => setTimeout(resolve, 100));
    await outlook.list("inbox", 1);
  }
  assert.equal(calls.at(-1).authorization, state.next, "the cached token was dropped and the tab fetched a new one");
  assert.ok(state.pageLoads > loadsBefore);
});

test("falls back to the rendered page only when the service answers in an unknown format", async t => {
  const { outlook } = await fakeOutlook(t, { FindItem: () => json({ unexpected: true }), search: () => new Response("", { status: 503 }) });
  outlook.listRendered = async () => ({ rendered: true });
  assert.deepEqual(await outlook.list("inbox", 1), { rendered: true });
  outlook.searchRendered = async () => ({ rendered: true });
  await assert.rejects(outlook.search("x", 1), { code: "NETWORK_ERROR" }, "an outage is reported, not hidden behind a slow fallback");
  assert.throws(() => outlook.list("inbox", 41), { code: "INVALID_RANGE" });
});

test("calendar search lists the range in one call and reads events by stable ID", async t => {
  const items = [
    { ItemId: { Id: "EVENT1AAAAAAAA==" }, Subject: "Clarinet", Start: "2026-12-01T13:00:00+11:00", End: "2026-12-01T13:45:00+11:00" },
    { ItemId: { Id: "EVENT0AAAAAAAA==" }, Subject: "Day 1", Start: "2026-11-30T00:00:00+11:00", End: "2026-12-01T00:00:00+11:00", IsAllDayEvent: true },
    { ItemId: { Id: "EVENT2AAAAAAAA==" }, Subject: "Day 2", Start: "2026-12-01T00:00:00+11:00", End: "2026-12-02T00:00:00+11:00", IsAllDayEvent: true },
  ];
  const { outlook, calls } = await fakeOutlook(t, {
    GetCalendarView: () => json({ Body: { ResponseClass: "Success", Items: items } }),
    GetItem: call => json(answer(call.body.Body.ItemIds.map(({ Id }) => {
      const item = items.find(entry => entry.ItemId.Id === Id);
      return item ? success({ Items: [{ ...item, Body: { Value: "Notes" } }] }) : { ResponseClass: "Error", ResponseCode: "ErrorItemNotFound" };
    }))),
  });
  const calendar = new Calendar(outlook);
  const found = await calendar.search({ start: "2026-12-01", end: "2026-12-01", limit: 1 });
  assert.equal(calls[0].body.Body.RangeStart, "2026-12-01T00:00:00.000");
  assert.equal(calls[0].body.Body.RangeEnd, "2026-12-02T00:00:00.000");
  assert.deepEqual(found.events.map(e => e.title), ["Day 2"], "events only touching the range edge are left out; sorted by start");
  assert.equal(found.truncated, true);
  assert.deepEqual((await calendar.search({ start: "2026-12-01", query: "CLAR" })).events.map(e => e.title), ["Clarinet"]);
  const id = found.events[0].event_id;
  assert.match(id, /^ev2\./);
  const read = await calendar.read(id);
  assert.deepEqual([read.title, read.when, read.body_markdown], ["Day 2", "All day, Tue 1 Dec 2026", "Notes"]);
  const batch = await calendar.readEvents([id, encodeId("ev2.", "GONE0000==")]);
  assert.equal(batch.results[0].data.title, "Day 2");
  assert.equal(batch.results[1].error.code, "UNKNOWN_EVENT");
});
