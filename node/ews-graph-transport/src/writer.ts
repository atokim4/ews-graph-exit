import { x, xt } from "./xml";
import { CLASS_PROP, extProp, MessageQuery, SIZE_PROP } from "./schema";
import { encodeAttachmentId } from "./ids";

/** Graph resources -> EWS types elements. Element order follows the EWS schema sequences (the client reads in order). */

export function utc(iso: string | null | undefined): string | undefined {
  if (!iso) return undefined;
  const t = Date.parse(/[zZ]|[+-]\d\d:\d\d$/.test(iso) ? iso : iso + "Z");
  return Number.isNaN(t) ? undefined : new Date(t).toISOString().replace(/\.\d{3}Z$/, "Z");
}

export function itemId(ewsId: string, changeKey?: string | null): string {
  return x("t:ItemId", { Id: ewsId, ChangeKey: changeKey ?? undefined });
}

function mailbox(r: any): string | undefined {
  const a = r?.emailAddress;
  if (!a) return undefined;
  return x("t:Mailbox", null, xt("t:Name", a.name ?? a.address ?? ""), xt("t:EmailAddress", a.address ?? ""), xt("t:RoutingType", "SMTP"), xt("t:MailboxType", "OneOff"));
}

function recipients(name: string, list: any[] | undefined): string | undefined {
  if (!list || list.length === 0) return undefined;
  return x(name, null, list.map(mailbox));
}

function cap(s: string | undefined, fallback: string): string {
  return s ? s[0].toUpperCase() + s.slice(1) : fallback;
}

export interface MessageXmlInput {
  msg: any;
  ewsId: string;
  ewsParentId?: string;
  q: MessageQuery;
  /** GetItem: write body + attachments; FindItem/Sync: never recipients/body. */
  forBind: boolean;
  /** Body already resolved to the type the client asked for. */
  body?: { type: "HTML" | "Text"; content: string };
}

export function messageXml({ msg, ewsId, ewsParentId, q, forBind, body }: MessageXmlInput): string {
  if (q.idOnly && q.select.length <= 2 && q.expand.length === 0) return x("t:Message", null, itemId(ewsId, msg.changeKey));
  const has = (k: string) => q.select.includes(k) && msg[k] !== undefined;
  const parts: (string | undefined)[] = [itemId(ewsId, msg.changeKey)];
  if (has("parentFolderId") && ewsParentId) parts.push(x("t:ParentFolderId", { Id: ewsParentId }));
  const cls = extProp(msg, CLASS_PROP);
  if (cls !== undefined) parts.push(xt("t:ItemClass", cls));
  if (has("subject")) parts.push(xt("t:Subject", msg.subject ?? ""));
  if (body) parts.push(xt("t:Body", body.content, { BodyType: body.type }));
  if (forBind && Array.isArray(msg.attachments) && msg.attachments.length > 0)
    parts.push(x("t:Attachments", null, msg.attachments.map((a: any) => attachmentXml(msg.id, a, false))));
  if (has("receivedDateTime")) parts.push(xt("t:DateTimeReceived", utc(msg.receivedDateTime)));
  const size = extProp(msg, SIZE_PROP);
  if (size !== undefined) parts.push(xt("t:Size", size));
  if (has("categories") && msg.categories?.length) parts.push(x("t:Categories", null, msg.categories.map((c: string) => xt("t:String", c))));
  if (has("importance")) parts.push(xt("t:Importance", cap(msg.importance, "Normal")));
  if (has("isDraft")) parts.push(xt("t:IsDraft", !!msg.isDraft));
  if (has("sentDateTime")) parts.push(xt("t:DateTimeSent", utc(msg.sentDateTime)));
  if (has("createdDateTime")) parts.push(xt("t:DateTimeCreated", utc(msg.createdDateTime)));
  if (has("hasAttachments")) parts.push(xt("t:HasAttachments", !!msg.hasAttachments));
  if (has("sender") && msg.sender) parts.push(x("t:Sender", null, mailbox(msg.sender)));
  if (forBind) {
    if (has("toRecipients")) parts.push(recipients("t:ToRecipients", msg.toRecipients));
    if (has("ccRecipients")) parts.push(recipients("t:CcRecipients", msg.ccRecipients));
    if (has("bccRecipients")) parts.push(recipients("t:BccRecipients", msg.bccRecipients));
  }
  if (has("from") && msg.from) parts.push(x("t:From", null, mailbox(msg.from)));
  if (has("internetMessageId")) parts.push(xt("t:InternetMessageId", msg.internetMessageId));
  if (has("isRead")) parts.push(xt("t:IsRead", !!msg.isRead));
  return x("t:Message", null, parts);
}

const SHOW_AS: Record<string, string> = { free: "Free", tentative: "Tentative", busy: "Busy", oof: "OOF", workingElsewhere: "WorkingElsewhere", unknown: "NoData" };
const EVENT_TYPE: Record<string, string> = { singleInstance: "Single", occurrence: "Occurrence", exception: "Exception", seriesMaster: "RecurringMaster" };

/** Graph event (requested with Prefer: outlook.timezone="UTC") -> t:CalendarItem. */
export function eventXml(ev: any, ewsId: string, ewsParentId: string | undefined, withBody: boolean): string {
  const parts: (string | undefined)[] = [itemId(ewsId, ev.changeKey)];
  if (ewsParentId) parts.push(x("t:ParentFolderId", { Id: ewsParentId }));
  parts.push(xt("t:ItemClass", "IPM.Appointment"));
  if (ev.subject !== undefined) parts.push(xt("t:Subject", ev.subject ?? ""));
  if (withBody && ev.body) parts.push(xt("t:Body", ev.body.content ?? "", { BodyType: ev.body.contentType === "text" ? "Text" : "HTML" }));
  if (ev.categories?.length) parts.push(x("t:Categories", null, ev.categories.map((c: string) => xt("t:String", c))));
  if (ev.importance) parts.push(xt("t:Importance", cap(ev.importance, "Normal")));
  if (ev.createdDateTime) parts.push(xt("t:DateTimeCreated", utc(ev.createdDateTime)));
  if (ev.hasAttachments !== undefined) parts.push(xt("t:HasAttachments", !!ev.hasAttachments));
  if (ev.start) parts.push(xt("t:Start", eventTime(ev.start)));
  if (ev.end) parts.push(xt("t:End", eventTime(ev.end)));
  if (ev.isAllDay !== undefined) parts.push(xt("t:IsAllDayEvent", !!ev.isAllDay));
  if (ev.showAs) parts.push(xt("t:LegacyFreeBusyStatus", SHOW_AS[ev.showAs] ?? "Busy"));
  if (ev.location) parts.push(xt("t:Location", ev.location.displayName ?? ""));
  if (ev.type) parts.push(xt("t:CalendarItemType", EVENT_TYPE[ev.type] ?? "Single"));
  if (ev.organizer) parts.push(x("t:Organizer", null, mailbox(ev.organizer)));
  return x("t:CalendarItem", null, parts);
}

/** {dateTime, timeZone} -> UTC; only UTC is accepted because every event request sends Prefer: outlook.timezone="UTC". */
function eventTime(t: any): string | undefined {
  if (t?.timeZone && !/^(UTC|Etc\/UTC|Coordinated Universal Time)$/i.test(t.timeZone))
    throw new Error(`Graph returned an event time in ${t.timeZone} despite Prefer: outlook.timezone="UTC".`);
  return utc(t?.dateTime);
}

export function attachmentXml(restMessageId: string, a: any, withContent: boolean): string {
  if (a["@odata.type"] && !/fileAttachment$/.test(a["@odata.type"]))
    return x("t:ItemAttachment", null, x("t:AttachmentId", { Id: encodeAttachmentId(restMessageId, a.id) }), xt("t:Name", a.name ?? ""));
  return x("t:FileAttachment", null,
    x("t:AttachmentId", { Id: encodeAttachmentId(restMessageId, a.id) }),
    xt("t:Name", a.name ?? ""),
    xt("t:ContentType", a.contentType ?? "application/octet-stream"),
    a.contentId ? xt("t:ContentId", a.contentId) : undefined,
    xt("t:Size", a.size ?? 0),
    a.lastModifiedDateTime ? xt("t:LastModifiedTime", utc(a.lastModifiedDateTime)!.replace(/Z$/, "")) : undefined,
    xt("t:IsInline", !!a.isInline),
    xt("t:IsContactPhoto", false),
    withContent ? xt("t:Content", a.contentBytes ?? "") : undefined);
}

export function folderXml(f: any, ewsId: string, ewsParentId: string | undefined, isCalendar: boolean, idOnly: boolean): string {
  const tag = isCalendar ? "t:CalendarFolder" : "t:Folder";
  if (idOnly) return x(tag, null, x("t:FolderId", { Id: ewsId }));
  return x(tag, null,
    x("t:FolderId", { Id: ewsId, ChangeKey: f.changeKey ?? undefined }),
    ewsParentId ? x("t:ParentFolderId", { Id: ewsParentId }) : undefined,
    xt("t:FolderClass", isCalendar ? "IPF.Appointment" : "IPF.Note"),
    xt("t:DisplayName", isCalendar ? f.name : f.displayName),
    isCalendar ? undefined : xt("t:TotalCount", f.totalItemCount ?? 0),
    isCalendar ? undefined : xt("t:ChildFolderCount", f.childFolderCount ?? 0),
    isCalendar ? undefined : xt("t:UnreadCount", f.unreadItemCount ?? 0));
}
