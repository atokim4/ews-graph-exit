"use strict";
/**
 * Call-site programs written against ews-javascript-api the way production Node code calls it (patterns taken
 * from the census dev split: FindItems + ItemView paging, SearchFilter, EmailMessage.Bind, LoadPropertiesForItems,
 * FindAppointments + CalendarView, send with attachments, Update, Move, Delete, SyncFolderItems, impersonation).
 * Each runs twice: real ews-javascript-api -> EWS stub, and the same library with GraphXhrApi -> Graph stub.
 * Nothing in this file may know which transport is in use.
 */
const crypto = require("crypto");

class Transcript {
  constructor() { this.lines = []; }
  line(label, ...values) { this.lines.push(label + ": " + values.map(fmt).join(" | ")); }
  toString() { return this.lines.join("\n") + (this.lines.length ? "\n" : ""); }
}

function fmt(v) {
  if (v === null || v === undefined) return "null";
  if (typeof v === "boolean") return v ? "true" : "false";
  if (typeof v === "string") return v.replace(/\r/g, "\\r").replace(/\n/g, "\\n");
  if (v && typeof v.ToISOString === "function") return v.ToISOString().replace(/\.\d{3}Z$/, "Z"); // ews DateTime
  return String(v);
}

const OWNER = "svc.mailbox@example.com";

function addr(a) { return a ? a.Address : null; }

async function findInboxPaged(ews, s, t) {
  const view = new ews.ItemView(5);
  let page = 0, more = true;
  while (more) {
    const r = await s.FindItems(ews.WellKnownFolderName.Inbox, view);
    t.line("page", page++, r.Items.length, r.TotalCount, r.MoreAvailable);
    for (const i of r.Items) t.line("item", i.Subject, i.DateTimeReceived, addr(i.From), i.IsRead, i.HasAttachments, i.Importance);
    more = r.MoreAvailable;
    view.Offset = r.NextPageOffset ?? view.Offset + 5;
  }
}

async function findUnreadSorted(ews, s, t) {
  const view = new ews.ItemView(10);
  view.OrderBy.Add(ews.ItemSchema.DateTimeReceived, ews.SortDirection.Descending);
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false), view);
  t.line("unread", r.TotalCount, r.Items.length);
  for (const i of r.Items) t.line("item", i.Subject, i.DateTimeReceived, i.IsRead);
}

async function findAndFilter(ews, s, t) {
  const f = new ews.SearchFilter.SearchFilterCollection(ews.LogicalOperator.And, [
    new ews.SearchFilter.IsEqualTo(ews.ItemSchema.HasAttachments, true),
    new ews.SearchFilter.IsGreaterThan(ews.ItemSchema.DateTimeReceived, new ews.DateTime("2026-11-05T00:00:00Z")),
    new ews.SearchFilter.ContainsSubstring(ews.ItemSchema.Subject, "ORDER", ews.ContainmentMode.Substring, ews.ComparisonMode.IgnoreCase),
  ]);
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, f, new ews.ItemView(50));
  t.line("hits", r.TotalCount);
  for (const i of r.Items) t.line("item", i.Subject, i.HasAttachments, i.DateTimeReceived);
}

async function findOrNotFilter(ews, s, t) {
  const f = new ews.SearchFilter.SearchFilterCollection(ews.LogicalOperator.Or, [
    new ews.SearchFilter.IsEqualTo(ews.ItemSchema.Importance, ews.Importance.High),
    new ews.SearchFilter.Not(new ews.SearchFilter.ContainsSubstring(ews.ItemSchema.Subject, "e", ews.ContainmentMode.Substring, ews.ComparisonMode.IgnoreCase)),
  ]);
  const view = new ews.ItemView(50);
  view.OrderBy.Add(ews.ItemSchema.DateTimeReceived, ews.SortDirection.Ascending);
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, f, view);
  t.line("hits", r.TotalCount);
  for (const i of r.Items) t.line("item", i.Subject, i.Importance);
}

async function bindBodies(ews, s, t, bodyType) {
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(6));
  for (const i of r.Items) {
    const ps = new ews.PropertySet(ews.BasePropertySet.FirstClassProperties);
    if (bodyType !== undefined) ps.RequestedBodyType = bodyType;
    const m = await ews.EmailMessage.Bind(s, i.Id, ps);
    t.line("msg", m.Subject, ews.BodyType[m.Body.BodyType], m.Body.Text);
    const to = [];
    for (const a of m.ToRecipients.GetEnumerator()) to.push(a.Address);
    const cc = [];
    for (const a of m.CcRecipients.GetEnumerator()) cc.push(a.Address);
    t.line("rcpt", to.join(","), cc.join(","), m.Size, m.ItemClass);
  }
}

async function loadPropertiesForItems(ews, s, t) {
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(8));
  const ps = new ews.PropertySet(ews.BasePropertySet.IdOnly, [ews.ItemSchema.Subject, ews.ItemSchema.Body, ews.EmailMessageSchema.From]);
  ps.RequestedBodyType = ews.BodyType.Text;
  await s.LoadPropertiesForItems(r.Items, ps);
  for (const i of r.Items) t.line("item", i.Subject, addr(i.From), i.Body.Text.length, i.Body.Text.split("\n")[0]);
}

async function downloadAttachments(ews, s, t) {
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.SearchFilter.IsEqualTo(ews.ItemSchema.HasAttachments, true), new ews.ItemView(4));
  for (const i of r.Items) {
    const m = await ews.EmailMessage.Bind(s, i.Id, new ews.PropertySet(ews.BasePropertySet.IdOnly, [ews.ItemSchema.Subject, ews.ItemSchema.Attachments]));
    t.line("msg", m.Subject, m.Attachments.Count);
    for (const a of m.Attachments.GetEnumerator()) {
      await a.Load();
      const bytes = Buffer.from(a.Base64Content, "base64");
      t.line("att", a.Name, a.ContentType, a.Size, bytes.length, crypto.createHash("sha256").update(bytes).digest("hex").slice(0, 12), a.IsInline);
    }
  }
}

async function sentSubjects(ews, s, t, label) {
  const view = new ews.ItemView(10);
  const r = await s.FindItems(ews.WellKnownFolderName.SentItems, view);
  t.line(label, r.TotalCount);
  for (const i of r.Items) t.line("sent", i.Subject, i.HasAttachments);
}

async function sendHtml(ews, s, t) {
  const m = new ews.EmailMessage(s);
  m.Subject = "Build #4512 failed";
  m.Body = new ews.MessageBody(ews.BodyType.HTML, "<p>Step <b>test</b> failed.</p>");
  m.ToRecipients.Add("ava.stone@example.com");
  m.CcRecipients.Add("Chen Wu", "chen.wu@example.com");
  m.Importance = ews.Importance.High;
  await m.SendAndSaveCopy();
  await sentSubjects(ews, s, t, "sentItems");
  const r = await s.FindItems(ews.WellKnownFolderName.SentItems, new ews.ItemView(1));
  const b = await ews.EmailMessage.Bind(s, r.Items[0].Id, ews.PropertySet.FirstClassProperties);
  t.line("bound", b.Subject, ews.BodyType[b.Body.BodyType], b.Body.Text, b.Importance, b.ToRecipients.Count, b.CcRecipients.Count, b.IsDraft);
}

async function sendWithAttachment(ews, s, t) {
  const m = new ews.EmailMessage(s);
  m.Subject = "Nightly export";
  m.Body = new ews.MessageBody(ews.BodyType.Text, "CSV attached.\nRows: 3");
  m.ToRecipients.Add("billing@vendor.example.net");
  m.Attachments.AddFileAttachment("export.csv", Buffer.from("id,amount\n1,10\n2,20\n3,30\n").toString("base64"));
  await m.SendAndSaveCopy();
  const r = await s.FindItems(ews.WellKnownFolderName.SentItems, new ews.ItemView(1));
  const b = await ews.EmailMessage.Bind(s, r.Items[0].Id, new ews.PropertySet(ews.BasePropertySet.FirstClassProperties, [ews.ItemSchema.Attachments]));
  t.line("bound", b.Subject, ews.BodyType[b.Body.BodyType], b.Body.Text, b.HasAttachments, b.Attachments.Count);
  for (const a of b.Attachments.GetEnumerator()) {
    await a.Load();
    t.line("att", a.Name, a.ContentType, Buffer.from(a.Base64Content, "base64").toString("utf8"));
  }
}

async function saveDraftThenSend(ews, s, t) {
  const m = new ews.EmailMessage(s);
  m.Subject = "Draft: quarterly numbers";
  m.Body = new ews.MessageBody(ews.BodyType.HTML, "<p>Numbers inside</p>");
  m.ToRecipients.Add("dana@partner.example.org");
  m.Attachments.AddFileAttachment("numbers.txt", Buffer.from("q4=42").toString("base64"));
  await m.Save(ews.WellKnownFolderName.Drafts);
  const drafts = await s.FindItems(ews.WellKnownFolderName.Drafts, new ews.ItemView(10));
  t.line("drafts", drafts.TotalCount, drafts.Items.map((i) => i.Subject).join(";"), drafts.Items.map((i) => i.IsDraft).join(";"));
  await m.Send(); // EWS: send without keeping a copy
  const after = await s.FindItems(ews.WellKnownFolderName.Drafts, new ews.ItemView(10));
  t.line("draftsAfter", after.TotalCount);
  const sent = await s.FindItems(ews.WellKnownFolderName.SentItems, new ews.ItemView(10));
  t.line("sentItems", sent.TotalCount);
}

async function markReadAndMove(ews, s, t) {
  const support = await s.FindFolders(ews.WellKnownFolderName.Inbox,
    new ews.SearchFilter.IsEqualTo(ews.FolderSchema.DisplayName, "Support"), new ews.FolderView(5));
  t.line("folders", support.TotalCount, support.Folders.map((f) => f.DisplayName).join(","));
  const target = support.Folders[0];
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false), new ews.ItemView(3));
  for (const i of r.Items) {
    i.IsRead = true;
    i.Categories.Add("Triaged");
    await i.Update(ews.ConflictResolutionMode.AutoResolve);
    const moved = await i.Move(target.Id);
    t.line("moved", i.Subject, moved !== null && moved !== undefined);
  }
  const inSupport = await s.FindItems(target.Id, new ews.ItemView(10));
  for (const i of inSupport.Items) t.line("support", i.Subject, i.IsRead, i.Categories.GetEnumerator ? i.Categories.GetEnumerator().join(",") : String(i.Categories));
  const inboxUnread = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false), new ews.ItemView(50));
  t.line("inboxUnread", inboxUnread.TotalCount);
}

async function findFoldersDeep(ews, s, t) {
  const view = new ews.FolderView(100);
  view.Traversal = ews.FolderTraversal.Deep;
  const r = await s.FindFolders(ews.WellKnownFolderName.MsgFolderRoot, view);
  t.line("folders", r.TotalCount);
  for (const f of r.Folders) t.line("folder", f.DisplayName, f.TotalCount, f.ChildFolderCount);
}

async function getInboxFolder(ews, s, t) {
  const f = await ews.Folder.Bind(s, ews.WellKnownFolderName.Inbox);
  t.line("inbox", f.DisplayName, f.TotalCount, f.UnreadCount, f.ChildFolderCount);
  const kids = await f.FindFolders(new ews.FolderView(10));
  for (const k of kids.Folders) t.line("child", k.DisplayName, k.TotalCount);
}

async function calendarView(ews, s, t) {
  const view = new ews.CalendarView(new ews.DateTime("2026-12-15T00:00:00Z"), new ews.DateTime("2026-12-21T00:00:00Z"));
  const r = await s.FindAppointments(ews.WellKnownFolderName.Calendar, view);
  t.line("appointments", r.TotalCount, r.Items.length);
  for (const a of r.Items) t.line("appt", a.Subject, a.Start, a.End, a.Location, a.IsAllDayEvent, addr(a.Organizer));
  const first = await ews.Appointment.Bind(s, r.Items[0].Id);
  t.line("bound", first.Subject, first.Body.Text, first.Location);
}

async function syncFolderItems(ews, s, t) {
  let state = null, more = true, round = 0;
  const ps = ews.PropertySet.FirstClassProperties;
  while (more) {
    const c = await s.SyncFolderItems(new ews.FolderId(ews.WellKnownFolderName.Inbox), ps, null, 7, ews.SyncFolderItemsScope.NormalItems, state);
    t.line("round", round++, c.Count, c.MoreChangesAvailable);
    for (const ch of c.GetEnumerator()) t.line("initial", ews.ChangeType[ch.ChangeType], ch.Item ? ch.Item.Subject : null);
    state = c.SyncState;
    more = c.MoreChangesAvailable;
  }
  // changes after the initial sync: mark one read, hard-delete one, send one (the stub does not deliver to self)
  const unread = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.SearchFilter.IsEqualTo(ews.EmailMessageSchema.IsRead, false), new ews.ItemView(2));
  unread.Items[0].IsRead = true;
  await unread.Items[0].Update(ews.ConflictResolutionMode.AlwaysOverwrite);
  await unread.Items[1].Delete(ews.DeleteMode.HardDelete);
  const m = new ews.EmailMessage(s);
  m.Subject = "Note to self";
  m.Body = new ews.MessageBody(ews.BodyType.Text, "remember");
  m.ToRecipients.Add(OWNER);
  await m.SendAndSaveCopy();
  const c = await s.SyncFolderItems(new ews.FolderId(ews.WellKnownFolderName.Inbox), ps, null, 50, ews.SyncFolderItemsScope.NormalItems, state);
  t.line("delta", c.Count, c.MoreChangesAvailable);
  for (const ch of c.GetEnumerator()) t.line("change", ews.ChangeType[ch.ChangeType], ch.Item ? ch.Item.Subject : null);
  const again = await s.SyncFolderItems(new ews.FolderId(ews.WellKnownFolderName.Inbox), ps, null, 50, ews.SyncFolderItemsScope.NormalItems, c.SyncState);
  t.line("quiet", again.Count);
}

async function bindNotFound(ews, s, t) {
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(1));
  const id = r.Items[0].Id;
  await r.Items[0].Delete(ews.DeleteMode.HardDelete);
  try {
    await ews.EmailMessage.Bind(s, id);
    t.line("bound", "unexpected");
  } catch (e) {
    t.line("error", e.constructor && e.constructor.name, ews.ServiceError[e.ErrorCode]);
  }
}

async function deleteToDeletedItems(ews, s, t) {
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(3));
  await r.Items[0].Delete(ews.DeleteMode.MoveToDeletedItems);
  await r.Items[1].Delete(ews.DeleteMode.HardDelete);
  const del = await s.FindItems(ews.WellKnownFolderName.DeletedItems, new ews.ItemView(10));
  t.line("deletedItems", del.TotalCount, del.Items.map((i) => i.Subject).join(";"));
  const inbox = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(1));
  t.line("inbox", inbox.TotalCount);
}

async function impersonatedFind(ews, s, t) {
  s.ImpersonatedUserId = new ews.ImpersonatedUserId(ews.ConnectingIdType.SmtpAddress, OWNER);
  const r = await s.FindItems(ews.WellKnownFolderName.Inbox, new ews.ItemView(3));
  for (const i of r.Items) t.line("item", i.Subject);
}

async function containsCaseSensitive(ews, s, t) {
  for (const mode of [ews.ComparisonMode.Exact, ews.ComparisonMode.IgnoreCase]) {
    try {
      const r = await s.FindItems(ews.WellKnownFolderName.Inbox,
        new ews.SearchFilter.ContainsSubstring(ews.ItemSchema.Subject, "weekly", ews.ContainmentMode.Substring, mode), new ews.ItemView(50));
      t.line("hits", ews.ComparisonMode[mode], r.TotalCount);
    } catch (e) {
      t.line("error", ews.ServiceError[e.ErrorCode], e.message);
    }
  }
}

const SCENARIOS = {
  find_inbox_paged: findInboxPaged,
  find_unread_sorted: findUnreadSorted,
  find_and_filter: findAndFilter,
  find_or_not_filter: findOrNotFilter,
  bind_body_text: (ews, s, t) => bindBodies(ews, s, t, ews.BodyType.Text),
  bind_body_best: (ews, s, t) => bindBodies(ews, s, t, undefined),
  load_properties_for_items: loadPropertiesForItems,
  download_attachments: downloadAttachments,
  send_html: sendHtml,
  send_with_attachment: sendWithAttachment,
  save_draft_then_send: saveDraftThenSend,
  mark_read_and_move: markReadAndMove,
  find_folders_deep: findFoldersDeep,
  get_inbox_folder: getInboxFolder,
  calendar_view: calendarView,
  sync_folder_items: syncFolderItems,
  bind_not_found: bindNotFound,
  delete_to_deleted_items: deleteToDeletedItems,
  impersonated_find: impersonatedFind,
  contains_case_sensitive: containsCaseSensitive,
};

async function run(name, ews, service) {
  const t = new Transcript();
  try {
    await SCENARIOS[name](ews, service, t);
  } catch (e) {
    t.line("exception", e && e.constructor && e.constructor.name, e && (e.message || e.Message || String(e)));
  }
  return t.toString();
}

module.exports = { SCENARIOS, run, OWNER };
