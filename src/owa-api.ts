/**
 * Outlook Web's own mailbox service (/owa/service.svc and /searchservice), called directly from Node
 * with the bearer token the signed-in Outlook tab already uses. It is undocumented, so requests mirror
 * what Outlook Web sends and any answer that is not the expected shape is reported, never guessed at.
 */
import { randomUUID } from "node:crypto";
import { formatBody, prefixEnd } from "./format.js";
import { MailError } from "./outlook.js";

/** What a call needs: the tab's bearer token, its mailbox anchor, the Outlook origin and the mailbox time zone. */
export type OwaSession = { authorization: string; anchor?: string; origin: string; timeZone?: string; expiresAt: number };

export type InboxRow = { sender: string; subject: string; received_at: string | null };

export const serviceRequest = /^\/owa\/service\.svc$/;

/** Reads the token from one of the page's own service requests, or undefined if it carries none. */
export function tokenFrom(headers: Record<string, string>) {
  const authorization = headers.authorization;
  if (!authorization || !/^Bearer [\w-]+\.[\w-]+\.[\w-]*$/.test(authorization)) return undefined;
  return { authorization, anchor: headers["x-anchormailbox"] || undefined, expiresAt: tokenExpiry(authorization) };
}

/** The JWT exp claim in milliseconds, or 0 (already expired) when it cannot be read. */
export function tokenExpiry(authorization: string) {
  try {
    const claims = JSON.parse(Buffer.from(authorization.split(".")[1], "base64url").toString("utf8"));
    return typeof claims.exp === "number" ? claims.exp * 1000 : 0;
  } catch {
    return 0;
  }
}

/** The Windows time zone id Outlook Web puts in its request headers (e.g. "AUS Eastern Standard Time"). */
export function timeZoneFrom(body: string | null | undefined, encodedBody?: string) {
  let text = body ?? "";
  if (!text && encodedBody) {
    try { text = decodeURIComponent(encodedBody); } catch { return undefined; }
  }
  const match = /"TimeZoneDefinition"\s*:\s*\{[^{}]*?"Id"\s*:\s*"([A-Za-z0-9 .()+\-_]{1,100})"/.exec(text);
  return match?.[1];
}

// --- IDs ---------------------------------------------------------------------------------------

/** Mail IDs from the mailbox service: "ow2." plus the Exchange item id. They survive restarts. */
export const mailIdPattern = /^ow2\.[A-Za-z0-9_-]{8,3000}$/;
/** Event IDs from the mailbox service: "ev2." plus the Exchange item id. They survive restarts. */
export const eventIdPattern = /^ev2\.[A-Za-z0-9_-]{8,3000}$/;

export const encodeId = (prefix: "ow2." | "ev2.", itemId: string) => prefix + Buffer.from(itemId, "utf8").toString("base64url");

export function decodeId(id: string, pattern: RegExp) {
  if (!pattern.test(id)) return undefined;
  const itemId = Buffer.from(id.slice(4), "base64url").toString("utf8");
  return /^[A-Za-z0-9+/=_-]{8,2000}$/.test(itemId) ? itemId : undefined;
}

// --- Transport ---------------------------------------------------------------------------------

const formatFailures = new WeakSet<Error>();

/** UI_CHANGED raised because the service answered in a way this adapter does not understand. */
function serviceFailure(message: string) {
  const error = new MailError("UI_CHANGED", message);
  formatFailures.add(error);
  return error;
}

/** True for failures where reading the rendered page instead may still work. */
export const isServiceFormatError = (error: unknown) => error instanceof Error && formatFailures.has(error);

type Fetch = typeof fetch;

export class MailboxService {
  /**
   * `session(rejected)` returns a usable session. When a call was rejected, it is passed back so the
   * owner can fetch a fresh token (unless another call already did).
   */
  constructor(
    private readonly session: (rejected?: OwaSession) => Promise<OwaSession>,
    private readonly fetchImpl: Fetch = fetch,
    private readonly timeoutMs = 20_000,
  ) {}

  service(action: string, body: object, signal?: AbortSignal, timeoutMs = this.timeoutMs) {
    return this.send(session => ({
      url: session.origin + "/owa/service.svc?action=" + encodeURIComponent(action) + "&app=Mail",
      headers: { action, "x-owa-actionsource": action, "x-req-source": "Mail", "content-type": "application/json; charset=utf-8" },
      body: {
        __type: action + "JsonRequest:#Exchange",
        Header: { __type: "JsonRequestHeaders:#Exchange", RequestServerVersion: "V2018_01_08",
          TimeZoneContext: { __type: "TimeZoneContext:#Exchange",
            TimeZoneDefinition: { __type: "TimeZoneDefinitionType:#Exchange", Id: session.timeZone ?? "UTC" } } },
        Body: body,
      },
    }), signal, timeoutMs);
  }

  search(entityRequest: object, signal?: AbortSignal) {
    return this.send(session => ({
      url: session.origin + "/searchservice/api/v2/query",
      headers: { "content-type": "application/json", "x-req-source": "Mail" },
      body: { Cvid: randomUUID(), LogicalId: randomUUID(), Scenario: { Name: "owa.react" }, TimeZone: session.timeZone ?? "UTC",
        TextDecorations: "Off", EntityRequests: [entityRequest] },
    }), signal, this.timeoutMs);
  }

  private async send(build: (session: OwaSession) => { url: string; headers: Record<string, string>; body: object },
    signal: AbortSignal | undefined, timeoutMs: number): Promise<unknown> {
    let session = await this.session();
    for (let attempt = 0; ; attempt++) {
      const { url, headers, body } = build(session);
      if (session.anchor) headers["x-anchormailbox"] = session.anchor;
      headers.authorization = session.authorization;
      const response = await this.fetchOnce(url, headers, body, signal, timeoutMs);
      if (response.status === 401 || response.status === 440) {
        if (attempt) throw serviceFailure("Outlook rejected a fresh mailbox token.");
        session = await this.session(session);
        continue;
      }
      if (response.status === 429 || response.status >= 500) {
        throw new MailError("NETWORK_ERROR", `Outlook's mailbox service is unavailable (HTTP ${response.status}). Try again.`);
      }
      if (!response.ok) throw serviceFailure(`Outlook's mailbox service answered HTTP ${response.status}.`);
      try {
        return await response.json();
      } catch {
        if (signal?.aborted) throw new MailError("CANCELLED", "The request was cancelled.");
        throw serviceFailure("Outlook's mailbox service answered in an unexpected format.");
      }
    }
  }

  private async fetchOnce(url: string, headers: Record<string, string>, body: object, signal: AbortSignal | undefined, timeoutMs: number) {
    const timeout = AbortSignal.timeout(timeoutMs);
    try {
      return await this.fetchImpl(url, { method: "POST", headers, body: JSON.stringify(body), redirect: "error",
        signal: signal ? AbortSignal.any([signal, timeout]) : timeout });
    } catch {
      if (signal?.aborted) throw new MailError("CANCELLED", "The request was cancelled.");
      if (timeout.aborted) throw new MailError("TIMEOUT", "Outlook's mailbox service took too long to respond. Try again.");
      throw new MailError("NETWORK_ERROR", "Could not reach Outlook. Check the network connection and try again.");
    }
  }
}

// --- Shared parsing ----------------------------------------------------------------------------

const property = (FieldURI: string) => ({ __type: "PropertyUri:#Exchange", FieldURI });
const itemId = (Id: string) => ({ __type: "ItemId:#Exchange", Id });
const text = (value: unknown) => typeof value === "string" ? value : "";
const clip = (value: string, max: number) => value.slice(0, prefixEnd(value, max));
const unexpected = () => serviceFailure("Outlook's mailbox service answered in an unexpected format.");

/** An ISO time in UTC, or null when Outlook sent none or an unreadable one. */
export function isoTime(value: unknown) {
  const raw = text(value);
  return raw && Number.isFinite(Date.parse(raw)) ? new Date(raw).toISOString() : null;
}

type Mailbox = { Name?: unknown; EmailAddress?: unknown };
type Item = Record<string, unknown> & { ItemId?: { Id?: unknown } };

function mailboxName(mailbox: Mailbox | undefined) {
  return text(mailbox?.Name) || text(mailbox?.EmailAddress);
}

function recipients(list: unknown) {
  if (!Array.isArray(list) || !list.length) return null;
  return list.map((entry: Mailbox) => {
    const name = text(entry?.Name), email = text(entry?.EmailAddress);
    return name && email && name !== email ? `${name} <${email}>` : name || email;
  }).filter(Boolean).join("; ") || null;
}

/** Per-item answers of GetItem-style calls, in request order. */
function responseMessages(body: unknown) {
  const items = (body as { Body?: { ResponseMessages?: { Items?: unknown } } })?.Body?.ResponseMessages?.Items;
  if (!Array.isArray(items)) throw unexpected();
  return items as { ResponseClass?: string; ResponseCode?: string; Items?: Item[]; RootFolder?: { Items?: Item[]; IncludesLastItemInRange?: boolean }; Attachments?: Item[] }[];
}

function itemFailure(code: string | undefined, kind: "message" | "event" | "attachment") {
  if (code && /^Error(?:ItemNotFound|InvalidIdMalformed|InvalidIdEmpty|InvalidIdNotAnItemAttachmentId|InvalidId|CannotUseItemIdForFolderId|AccessDenied)/.test(code)) {
    if (kind === "event") return new MailError("UNKNOWN_EVENT", "That event no longer exists. Run search_events again.");
    if (kind === "attachment") return new MailError("ATTACHMENT_UNAVAILABLE", "That attachment no longer exists.");
    return new MailError("UNKNOWN_MESSAGE", "That message no longer exists or the ID is invalid. Run search_mail or list_mail again.");
  }
  return serviceFailure(`Outlook's mailbox service could not read the item (${clip(code ?? "unknown error", 80)}).`);
}

// --- Mail lists --------------------------------------------------------------------------------

const fingerprintFields = ["Subject", "From", "Sender", "DateTimeReceived"];
const summaryShape = { __type: "ItemResponseShape:#Exchange", BaseShape: "IdOnly", AdditionalProperties: [
  ...fingerprintFields.map(property), property("IsRead"),
  property("HasAttachments"), property("Preview")] };

/** FindItem for a well-known folder, newest received first; in the inbox, Focused and Other together. */
export function folderRequest(folder: string, limit: number, unreadOnly = false) {
  return {
    ParentFolderIds: [{ __type: "DistinguishedFolderId:#Exchange", Id: folder }],
    ItemShape: summaryShape,
    Paging: { __type: "IndexedPageView:#Exchange", BasePoint: "Beginning", Offset: 0, MaxEntriesReturned: limit },
    ViewFilter: unreadOnly ? "Unread" : "All",
    // -1 is Focused and Other together; 0 and 1 are the Focused and Other tabs.
    FocusedViewFilter: -1,
    SortOrder: [{ __type: "SortResults:#Exchange", Order: "Descending", Path: property("DateTimeReceived") }],
    Traversal: "Shallow",
  };
}

export type MessageSummary = { message_id: string; sender: string; subject: string; received_at: string | null;
  has_attachments: boolean; snippet: string; unread: boolean };

export function inboxFingerprintRequest(limit: number) {
  return { ...folderRequest("inbox", limit), ItemShape: { ...summaryShape, AdditionalProperties: fingerprintFields.map(property) } };
}

function inboxRow(item: Item): InboxRow {
  const from = (item.From as { Mailbox?: Mailbox } | undefined)?.Mailbox ?? (item.Sender as { Mailbox?: Mailbox } | undefined)?.Mailbox;
  return { sender: mailboxName(from), subject: text(item.Subject), received_at: isoTime(item.DateTimeReceived) };
}

function summary(item: Item): MessageSummary | undefined {
  const id = text(item.ItemId?.Id);
  if (!id) return undefined;
  return { message_id: encodeId("ow2.", id), ...inboxRow(item), has_attachments: item.HasAttachments === true,
    snippet: clip(text(item.Preview).replace(/\s+/g, " ").trim(), 300), unread: item.IsRead === false };
}

function folderItems(body: unknown) {
  const [message] = responseMessages(body);
  if (message?.ResponseClass !== "Success" || !Array.isArray(message.RootFolder?.Items)) throw unexpected();
  return { items: message.RootFolder.Items,
    more: message.RootFolder.IncludesLastItemInRange === false };
}

export function parseFolder(body: unknown) {
  const { items, more } = folderItems(body);
  return { messages: items.flatMap(item => summary(item) ?? []), more };
}

/** Search across all mail folders (as Outlook Web does), newest first. */
export function searchRequest(query: string, limit: number) {
  return {
    EntityType: "Message", ContentSources: ["Exchange"],
    Filter: { Or: [{ Term: { DistinguishedFolderName: "msgfolderroot" } }, { Term: { DistinguishedFolderName: "DeletedItems" } }] },
    From: 0, Query: { QueryString: query }, Size: limit, Sort: [{ Field: "Time", SortDirection: "Desc" }],
  };
}

export function parseSearch(body: unknown): MessageSummary[] {
  const sets = (body as { EntitySets?: unknown })?.EntitySets;
  if (!Array.isArray(sets)) throw unexpected();
  const seen = new Set<string>();
  const messages: MessageSummary[] = [];
  for (const set of sets) {
    for (const resultSet of (set as { ResultSets?: unknown[] })?.ResultSets ?? []) {
      for (const result of (resultSet as { Results?: unknown[] })?.Results ?? []) {
        const source = (result as { Source?: Record<string, unknown> })?.Source;
        const id = text((source?.ItemId as { Id?: unknown } | undefined)?.Id);
        if (!source || !id || seen.has(id)) continue;
        seen.add(id);
        const from = ((source.From ?? source.Sender) as { EmailAddress?: { Name?: unknown; Address?: unknown } } | undefined)?.EmailAddress;
        messages.push({ message_id: encodeId("ow2.", id), sender: text(from?.Name) || text(from?.Address), subject: text(source.Subject),
          received_at: isoTime(source.DateTimeReceived), has_attachments: source.HasAttachments === true,
          snippet: clip(text(source.Preview).replace(/\s+/g, " ").trim(), 300), unread: source.IsRead === false });
      }
    }
  }
  return messages;
}

/** Rows for the mail fingerprint, with received_at normalised to UTC ISO. */
export function parseInbox(body: unknown): InboxRow[] {
  return folderItems(body).items.flatMap(item => text(item.ItemId?.Id) ? [inboxRow(item)] : []);
}

// --- Reading mail ------------------------------------------------------------------------------

export function getItemsRequest(ids: string[], properties: string[], bodyType?: "Text") {
  return {
    ItemShape: { __type: "ItemResponseShape:#Exchange", BaseShape: "IdOnly", ...(bodyType ? { BodyType: bodyType } : {}),
      AdditionalProperties: properties.map(property) },
    ItemIds: ids.map(itemId),
  };
}

export const messageProperties = ["Subject", "From", "Sender", "ToRecipients", "CcRecipients", "DateTimeReceived", "Body", "Attachments"];

type Attachment = { __type?: unknown; Name?: unknown; Size?: unknown; ContentType?: unknown; IsInline?: unknown; AttachmentId?: { Id?: unknown } };

/** Attachments a reader would see: inline images (signatures, embedded pictures) are left out. */
export function listedAttachments(item: Item) {
  const all = Array.isArray(item.Attachments) ? item.Attachments as Attachment[] : [];
  return all.filter(attachment => attachment?.IsInline !== true).map((attachment, index) => {
    const kind = text(attachment.__type);
    return { index, name: text(attachment.Name) || "attachment", id: text(attachment.AttachmentId?.Id),
      size_bytes: typeof attachment.Size === "number" ? attachment.Size : null,
      type: /ReferenceAttachment/.test(kind) ? "Cloud link" : /ItemAttachment/.test(kind) ? "Outlook item" : text(attachment.ContentType) || null,
      file: /FileAttachment/.test(kind), cloud: /ReferenceAttachment/.test(kind) };
  });
}

/** Mail text as Exchange renders it, with embedded-image placeholders shortened. */
function bodyText(item: Item) {
  return text((item.Body as { Value?: unknown } | undefined)?.Value)
    .replace(/\r\n?/g, "\n")
    .replace(/\[cid:[^\]\n]{1,300}\]/g, "(image)");
}

export function messageItems(body: unknown) {
  return responseMessages(body).map(message => message.ResponseClass === "Success" && message.Items?.[0]
    ? { item: message.Items[0] }
    : { error: itemFailure(message.ResponseCode, "message") });
}

export function mailFrom(item: Item, messageId: string, maxBodyChars: number) {
  const from = (item.From as { Mailbox?: Mailbox } | undefined)?.Mailbox ?? (item.Sender as { Mailbox?: Mailbox } | undefined)?.Mailbox;
  const attachments = listedAttachments(item);
  return {
    message_id: messageId, sender: mailboxName(from), subject: text(item.Subject),
    to: recipients(item.ToRecipients), cc: recipients(item.CcRecipients), received_at: isoTime(item.DateTimeReceived),
    attachment_names: attachments.map(attachment => attachment.name),
    attachments: attachments.map(({ index, name, size_bytes, type }) => ({ index, name, size_bytes, type })),
    ...formatBody([{ kind: "text", text: bodyText(item) }], maxBodyChars),
  };
}

export function attachmentRequest(attachmentId: string) {
  return { AttachmentIds: [{ __type: "AttachmentId:#Exchange", Id: attachmentId }] };
}

export function attachmentContent(body: unknown) {
  const [message] = responseMessages(body);
  if (message?.ResponseClass !== "Success") throw itemFailure(message?.ResponseCode, "attachment");
  const content = (message.Attachments?.[0] as { Content?: unknown } | undefined)?.Content;
  if (typeof content !== "string") throw new MailError("ATTACHMENT_UNAVAILABLE", "Outlook returned no file content for this attachment.");
  return Buffer.from(content, "base64");
}

// --- Calendar ----------------------------------------------------------------------------------

/** Events overlapping [start, end) in the mailbox time zone. Dates are YYYY-MM-DD. */
export function calendarViewRequest(start: string, endExclusive: string) {
  return {
    __type: "GetCalendarViewRequest:#Exchange",
    CalendarId: { __type: "TargetFolderId:#Exchange", BaseFolderId: { __type: "DistinguishedFolderId:#Exchange", Id: "calendar" } },
    RangeStart: start + "T00:00:00.000", RangeEnd: endExclusive + "T00:00:00.000",
  };
}

export type EventListing = { event_id: string; title: string; start: string; end: string; all_day: boolean; location: string | null; date: string };

function location(item: Item) {
  const name = text((item.Location as { DisplayName?: unknown } | undefined)?.DisplayName).trim();
  // Outlook fills this placeholder in when an event has no location.
  return name && name !== "No location provided" ? clip(name, 300) : null;
}

function listing(item: Item): EventListing | undefined {
  const id = text(item.ItemId?.Id), start = text(item.Start), end = text(item.End);
  if (!id || !Number.isFinite(Date.parse(start)) || !Number.isFinite(Date.parse(end))) return undefined;
  return { event_id: encodeId("ev2.", id), title: clip(text(item.Subject), 500), start, end, all_day: item.IsAllDayEvent === true,
    location: location(item), date: start.slice(0, 10) };
}

export function parseCalendarView(body: unknown) {
  const result = (body as { Body?: { ResponseClass?: unknown; Items?: unknown } })?.Body;
  if (result?.ResponseClass !== "Success" || !Array.isArray(result.Items)) throw unexpected();
  return (result.Items as Item[]).flatMap(item => listing(item) ?? []);
}

export const eventProperties = ["Subject", "Start", "End", "IsAllDayEvent", "Location", "RequiredAttendees", "OptionalAttendees",
  "Organizer", "IsRecurring", "CalendarItemType", "Body"];

const responses: Record<string, string> = { Accept: "Accepted", Decline: "Declined", Tentative: "Tentative",
  NoResponseReceived: "No response", Organizer: "Organizer" };

const weekdays = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/** A readable time range from the wall-clock digits Outlook sent (already in the mailbox time zone). */
function when(start: string, end: string, allDay: boolean) {
  const wall = (value: string) => new Date(value.slice(0, 19) + "Z");
  const day = (date: Date) => `${weekdays[date.getUTCDay()]} ${date.getUTCDate()} ${months[date.getUTCMonth()]} ${date.getUTCFullYear()}`;
  const time = (date: Date) => `${date.getUTCHours() % 12 || 12}:${String(date.getUTCMinutes()).padStart(2, "0")} ${date.getUTCHours() < 12 ? "am" : "pm"}`;
  const from = wall(start), to = wall(end);
  if (allDay) {
    const last = new Date(to.getTime() - 86_400_000);
    return last.getTime() <= from.getTime() ? `All day, ${day(from)}` : `All day, ${day(from)} – ${day(last)}`;
  }
  return start.slice(0, 10) === end.slice(0, 10)
    ? `${day(from)}, ${time(from)} – ${time(to)}`
    : `${day(from)}, ${time(from)} – ${day(to)}, ${time(to)}`;
}

export function eventItems(body: unknown) {
  return responseMessages(body).map(message => message.ResponseClass === "Success" && message.Items?.[0]
    ? { item: message.Items[0] }
    : { error: itemFailure(message.ResponseCode, "event") });
}

export function eventFrom(item: Item, eventId: string) {
  const base = listing(item);
  if (!base) throw unexpected();
  const people = [...(Array.isArray(item.RequiredAttendees) ? item.RequiredAttendees : []),
    ...(Array.isArray(item.OptionalAttendees) ? item.OptionalAttendees : [])] as { Mailbox?: Mailbox; ResponseType?: unknown }[];
  const kind = text(item.CalendarItemType);
  return {
    ...base, event_id: eventId,
    when: when(base.start, base.end, base.all_day),
    recurrence: item.IsRecurring === true || /^(?:Occurrence|Exception|RecurringMaster)$/.test(kind) ? "Recurring event" : null,
    attendees: people.slice(0, 40).flatMap(person => {
      const name = clip(mailboxName(person.Mailbox), 200);
      return name ? [{ name, response: responses[text(person.ResponseType)] ?? null }] : [];
    }),
    ...formatBody([{ kind: "text", text: bodyText(item) }], 12000),
  };
}
