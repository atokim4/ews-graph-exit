import * as fs from "fs";
import * as path from "path";

/**
 * Call-site audit for ews-javascript-api code: lists EWS calls in .js/.ts files that import the library and says
 * whether ews-graph-transport maps each one. It is a token-level scan (no type resolution), so it reports
 * "messages only" where the same method name (Save/Update/Delete) also exists on appointments and contacts.
 */
export type Status = "mapped" | "differs" | "messages-only" | "not-mapped" | "setup";

export interface Rule { op: string; status: Status; note?: string }

export const RULES: Record<string, Rule> = {
  FindItems: { op: "FindItem", status: "mapped" },
  FindAppointments: { op: "FindItem(CalendarView)", status: "mapped" },
  FindFolders: { op: "FindFolder", status: "mapped", note: "Deep traversal lists mail folders only (no Calendar/Contacts)" },
  SyncFolderItems: { op: "SyncFolderItems", status: "differs", note: "read-flag flips arrive as Update (Graph delta)" },
  SyncFolderHierarchy: { op: "SyncFolderHierarchy", status: "not-mapped", note: "Graph: /mailFolders/delta" },
  BindToItems: { op: "GetItem(batch)", status: "mapped" },
  LoadPropertiesForItems: { op: "GetItem(batch)", status: "mapped" },
  Bind: { op: "GetItem/GetFolder", status: "mapped", note: "messages, events (read), mail folders, default calendar" },
  Load: { op: "GetItem/GetAttachment", status: "mapped" },
  SendAndSaveCopy: { op: "CreateItem/SendItem", status: "mapped" },
  Send: { op: "SendItem", status: "mapped" },
  Save: { op: "CreateItem", status: "messages-only", note: "creating appointments/contacts/folders is not mapped" },
  Update: { op: "UpdateItem", status: "messages-only", note: "appointment/contact updates are not mapped" },
  Delete: { op: "DeleteItem", status: "messages-only", note: "appointment deletes are not mapped" },
  DeleteItems: { op: "DeleteItem", status: "mapped" },
  Move: { op: "MoveItem", status: "mapped" },
  Copy: { op: "CopyItem", status: "mapped" },
  AddFileAttachment: { op: "CreateItem/CreateAttachment", status: "mapped" },
  ResolveName: { op: "ResolveNames", status: "not-mapped", note: "Graph: /users?$filter or /me/people" },
  GetUserAvailability: { op: "GetUserAvailability", status: "not-mapped", note: "Graph: /calendar/getSchedule" },
  ConvertId: { op: "ConvertId", status: "not-mapped", note: "Graph: translateExchangeIds" },
  GetRoomLists: { op: "GetRoomLists", status: "not-mapped", note: "Graph: /places/microsoft.graph.roomlist" },
  GetRooms: { op: "GetRooms", status: "not-mapped", note: "Graph: /places/microsoft.graph.room" },
  ExpandGroup: { op: "ExpandDL", status: "not-mapped", note: "Graph: /groups/{id}/members" },
  CreateReply: { op: "CreateItem(Reply)", status: "not-mapped", note: "Graph: /messages/{id}/createReply" },
  Reply: { op: "CreateItem(Reply)", status: "not-mapped", note: "Graph: /messages/{id}/reply" },
  CreateForward: { op: "CreateItem(Forward)", status: "not-mapped", note: "Graph: /messages/{id}/createForward" },
  Forward: { op: "CreateItem(Forward)", status: "not-mapped", note: "Graph: /messages/{id}/forward" },
  SubscribeToStreamingNotifications: { op: "Subscribe", status: "not-mapped", note: "Graph change notifications" },
  SubscribeToPullNotifications: { op: "Subscribe", status: "not-mapped", note: "Graph delta or change notifications" },
  SubscribeToPushNotifications: { op: "Subscribe", status: "not-mapped", note: "Graph change notifications" },
  AddSubscription: { op: "GetStreamingEvents", status: "not-mapped", note: "Graph change notifications" },
  GetSearchableMailboxes: { op: "eDiscovery", status: "not-mapped", note: "Graph eDiscovery APIs" },
  SetUserOofSettings: { op: "SetUserOofSettings", status: "not-mapped", note: "Graph: PATCH /mailboxSettings" },
  GetUserOofSettings: { op: "GetUserOofSettings", status: "not-mapped", note: "Graph: GET /mailboxSettings" },
  EmptyFolder: { op: "EmptyFolder", status: "not-mapped" },
  MarkAllItemsAsRead: { op: "MarkAllItemsAsRead", status: "not-mapped" },
  AutodiscoverUrl: { op: "Autodiscover", status: "setup", note: "remove: set Url (any value) and the Graph transport" },
  ConfigureXHR: { op: "transport", status: "setup", note: "replace with ConfigureXHR(new GraphXhrApi(...))" },
  "new ExchangeService": { op: "setup", status: "setup" },
  "new WebCredentials": { op: "setup", status: "setup", note: "Graph needs OAuth: getToken" },
  "new OAuthCredentials": { op: "setup", status: "setup", note: "Graph token, not an EWS token" },
  "new ExchangeCredentials": { op: "setup", status: "setup" },
  "new ImpersonatedUserId": { op: "setup", status: "mapped", note: "becomes /users/{smtp}" },
  "new StreamingSubscriptionConnection": { op: "GetStreamingEvents", status: "not-mapped", note: "Graph change notifications" },
  "new ExtendedPropertyDefinition": { op: "ExtendedProperty", status: "not-mapped", note: "Graph singleValueExtendedProperties" },
  "new AutodiscoverService": { op: "Autodiscover", status: "setup" },
};

const EXT = /\.(c|m)?(j|t)sx?$/i;
const IMPORT = /(require\(\s*['"]ews-javascript-api['"]\s*\)|from\s+['"]ews-javascript-api['"])/;
const CALL = /\.\s*([A-Z][A-Za-z]+)\s*\(/g;
const NEW = /new\s+(?:[A-Za-z_$][\w$]*\.)?([A-Z][A-Za-z]+)\s*\(/g;
const SKIP_DIRS = new Set(["node_modules", ".git", "dist", "build", "out", "coverage", ".next", "vendor"]);

export interface Site { file: string; line: number; member: string; op: string; status: Status; note?: string }
export interface AuditReport { files: number; sites: Site[]; summary: Record<Status, number>; coveragePercent: number | null }

export function audit(root: string): AuditReport {
  const sites: Site[] = [];
  let files = 0;
  for (const file of walk(root)) {
    const text = fs.readFileSync(file, "utf8");
    if (!IMPORT.test(text)) continue;
    files++;
    const rel = path.relative(root, file);
    text.split("\n").forEach((line, i) => {
      if (/^\s*(\/\/|\*)/.test(line)) return;
      for (const m of line.matchAll(NEW)) {
        const r = RULES["new " + m[1]];
        if (r) sites.push({ file: rel, line: i + 1, member: "new " + m[1], ...r });
      }
      for (const m of line.matchAll(CALL)) {
        const r = RULES[m[1]];
        if (r) sites.push({ file: rel, line: i + 1, member: m[1], ...r });
      }
    });
  }
  const summary: Record<Status, number> = { mapped: 0, differs: 0, "messages-only": 0, "not-mapped": 0, setup: 0 };
  for (const s of sites) summary[s.status]++;
  const work = sites.length - summary.setup;
  return { files, sites, summary, coveragePercent: work === 0 ? null : Math.round((1000 * (summary.mapped + summary.differs)) / work) / 10 };
}

function* walk(dir: string): Generator<string> {
  let entries: fs.Dirent[];
  try { entries = fs.readdirSync(dir, { withFileTypes: true }); } catch { return; }
  for (const e of entries) {
    const p = path.join(dir, e.name);
    if (e.isDirectory()) { if (!SKIP_DIRS.has(e.name)) yield* walk(p); }
    else if (e.isFile() && EXT.test(e.name) && !e.name.endsWith(".d.ts")) {
      try { if (fs.statSync(p).size <= 1_000_000) yield p; } catch { /* unreadable: skip */ }
    }
  }
}

export function formatText(r: AuditReport): string {
  const s = r.summary;
  const lines = [
    `files importing ews-javascript-api: ${r.files}`,
    `EWS call sites: ${r.sites.length}  mapped ${s.mapped}  differs ${s.differs}  messages-only ${s["messages-only"]}  not-mapped ${s["not-mapped"]}  setup ${s.setup}`,
    `mapped by ews-graph-transport (excluding setup): ${r.coveragePercent === null ? "n/a" : r.coveragePercent + "%"} (messages-only sites count as not mapped until checked)`,
  ];
  for (const site of r.sites.filter((x) => x.status !== "mapped" && x.status !== "setup"))
    lines.push(`  ${site.file}:${site.line}  ${site.member}  -> ${site.op}  [${site.status}]${site.note ? "  " + site.note : ""}`);
  return lines.join("\n") + "\n";
}
