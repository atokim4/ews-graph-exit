import { El } from "./xml";
import { UnsupportedOnGraph } from "./errors";

export type ValueType = "string" | "date" | "bool" | "importance" | "int" | "address";

export interface FieldMap {
  /** Graph property path for $filter / $orderby; null = cannot filter or sort on Graph. */
  path: string | null;
  type: ValueType;
  /** Graph $select name that loads it. */
  select?: string;
}

/** EWS FieldURI -> Graph message property. Only exact equivalents are listed. */
export const MESSAGE_FIELDS: Record<string, FieldMap> = {
  "item:Subject": { path: "subject", type: "string", select: "subject" },
  "item:DateTimeReceived": { path: "receivedDateTime", type: "date", select: "receivedDateTime" },
  "item:DateTimeSent": { path: "sentDateTime", type: "date", select: "sentDateTime" },
  "item:DateTimeCreated": { path: "createdDateTime", type: "date", select: "createdDateTime" },
  "item:LastModifiedTime": { path: "lastModifiedDateTime", type: "date", select: "lastModifiedDateTime" },
  "item:Importance": { path: "importance", type: "importance", select: "importance" },
  "item:HasAttachments": { path: "hasAttachments", type: "bool", select: "hasAttachments" },
  "item:IsDraft": { path: "isDraft", type: "bool", select: "isDraft" },
  "item:Categories": { path: null, type: "string", select: "categories" },
  "item:ParentFolderId": { path: null, type: "string", select: "parentFolderId" },
  "item:Body": { path: null, type: "string", select: "body" },
  "item:Size": { path: null, type: "int" },
  "item:ItemClass": { path: null, type: "string" },
  "item:Attachments": { path: null, type: "string" },
  "item:InReplyTo": { path: null, type: "string" },
  "message:IsRead": { path: "isRead", type: "bool", select: "isRead" },
  "message:InternetMessageId": { path: "internetMessageId", type: "string", select: "internetMessageId" },
  "message:From": { path: "from/emailAddress/address", type: "address", select: "from" },
  "message:Sender": { path: "sender/emailAddress/address", type: "address", select: "sender" },
  "message:ToRecipients": { path: null, type: "address", select: "toRecipients" },
  "message:CcRecipients": { path: null, type: "address", select: "ccRecipients" },
  "message:BccRecipients": { path: null, type: "address", select: "bccRecipients" },
  "message:ConversationIndex": { path: null, type: "string" },
  "message:ConversationTopic": { path: null, type: "string" },
  "item:ConversationId": { path: "conversationId", type: "string", select: "conversationId" },
};

/** Properties of a FindItem / SyncFolderItems AllProperties shape (no body, no recipient lists, like Exchange). */
export const FIND_SELECT = [
  "id", "changeKey", "subject", "receivedDateTime", "sentDateTime", "createdDateTime", "importance", "hasAttachments",
  "categories", "parentFolderId", "isDraft", "isRead", "from", "sender", "internetMessageId",
];
/** GetItem AllProperties adds these. */
export const BIND_SELECT = [...FIND_SELECT, "body", "toRecipients", "ccRecipients", "bccRecipients"];

export const SIZE_PROP = "Integer 0x0E08"; // PidTagMessageSize
export const CLASS_PROP = "String 0x001A"; // PidTagMessageClass
export const NATIVE_BODY_PROP = "Integer 0x1016"; // PidTagNativeBody: 1 plain text, 3 HTML

export interface Shape {
  base: "IdOnly" | "Default" | "AllProperties";
  bodyType?: "Best" | "HTML" | "Text";
  additional: string[];
}

export function readShape(el: El | undefined): Shape {
  if (!el) return { base: "Default", additional: [] };
  const add = el.child("AdditionalProperties");
  const additional: string[] = [];
  for (const c of add?.children() ?? []) {
    if (c.name === "FieldURI") additional.push(c.attr("FieldURI") ?? "");
    else throw new UnsupportedOnGraph(`PropertySet:${c.name}`, "Extended (MAPI) and indexed properties are not mapped by the transport.");
  }
  return { base: (el.childText("BaseShape") ?? "Default") as Shape["base"], bodyType: el.childText("BodyType") as Shape["bodyType"], additional };
}

export interface MessageQuery {
  select: string[];
  expand: string[];
  wants: (fieldUri: string) => boolean;
  idOnly: boolean;
}

const ATT_EXPAND = "attachments($select=id,name,contentType,size,isInline,lastModifiedDateTime,contentId)";

/** $select/$expand for a message read. `forBind` = GetItem (adds body, recipients, attachments). */
export function messageQuery(shape: Shape, forBind: boolean): MessageQuery {
  const idOnly = shape.base === "IdOnly";
  const select = new Set<string>(["id", "changeKey"]);
  const expand = new Set<string>();
  const ext = new Set<string>();
  if (!idOnly) {
    for (const s of forBind ? BIND_SELECT : FIND_SELECT) select.add(s);
    ext.add(SIZE_PROP).add(CLASS_PROP);
    if (forBind) {
      expand.add(ATT_EXPAND);
      if (!shape.bodyType || shape.bodyType === "Best") ext.add(NATIVE_BODY_PROP);
    }
  }
  for (const uri of shape.additional) {
    if (uri === "item:Size") { ext.add(SIZE_PROP); continue; }
    if (uri === "item:ItemClass") { ext.add(CLASS_PROP); continue; }
    if (uri === "item:Attachments") { expand.add(ATT_EXPAND); continue; }
    if (uri === "item:Body" && (!shape.bodyType || shape.bodyType === "Best")) ext.add(NATIVE_BODY_PROP);
    if (uri.startsWith("calendar:")) continue; // calendar fields are read from events, not messages
    const f = MESSAGE_FIELDS[uri];
    if (!f?.select) throw new UnsupportedOnGraph(`PropertySet:${uri}`, "No Graph equivalent is mapped for this property.");
    select.add(f.select);
  }
  if (ext.size > 0) expand.add("singleValueExtendedProperties($filter=" + [...ext].map((e) => `id eq '${e}'`).join(" or ") + ")");
  const wanted = new Set(shape.additional);
  return { select: [...select], expand: [...expand], idOnly, wants: (uri) => !idOnly || wanted.has(uri) };
}

/** Value of an expanded single-value extended property; Graph may normalise the hex tag ("Integer 0xe08"). */
export function extProp(msg: any, tag: string): string | undefined {
  const [type, hex] = tag.split(" ");
  const want = parseInt(hex, 16);
  for (const p of msg?.singleValueExtendedProperties ?? []) {
    const [t, h] = String(p?.id ?? "").split(" ");
    if (t?.toLowerCase() === type.toLowerCase() && h && parseInt(h, 16) === want) return p.value;
  }
  return undefined;
}

/** EWS DistinguishedFolderId values Graph accepts as well-known mailFolder names. */
export const WELL_KNOWN_MAIL = new Set([
  "inbox", "drafts", "sentitems", "deleteditems", "junkemail", "outbox", "msgfolderroot", "archive", "clutter",
  "conflicts", "conversationhistory", "localfailures", "recoverableitemsdeletions", "scheduled", "searchfolders",
  "serverfailures", "syncissues",
]);
