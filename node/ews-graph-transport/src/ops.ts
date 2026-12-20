import { El, ProtocolError, SoapRequest, x, xt } from "./xml";
import { GraphClient, GraphHttpError } from "./graph";
import { decodeAttachmentId, decodeSyncState, encodeAttachmentId, encodeSyncState, IdTranslator } from "./ids";
import { EwsError, ewsCodeForGraph, UnsupportedOnGraph } from "./errors";
import { messageQuery, NATIVE_BODY_PROP, extProp, readShape, Shape, WELL_KNOWN_MAIL } from "./schema";
import { quote, translateQuery } from "./restriction";
import { attachmentXml, eventXml, folderXml, itemId, messageXml } from "./writer";

type Folder =
  | { kind: "mail"; seg: string; ewsId?: string }
  | { kind: "calendar"; path: string; ewsId?: string };

interface Msg {
  content: string[];
  error?: { code: string; text: string };
}

const UTC = 'outlook.timezone="UTC"';
const DELETE_AFTER_SUBMIT = "Boolean 0x0E01"; // PidTagDeleteAfterSubmit
const TEXT_BODY = 'outlook.body-content-type="text"';
const EVENT_SELECT = "id,changeKey,subject,start,end,isAllDay,location,showAs,type,organizer,createdDateTime,hasAttachments,importance,categories";

/** Mail operations only; everything else is refused with a pointer to the Graph alternative. */
const NOT_MAPPED: Record<string, string> = {
  Subscribe: "EWS push/pull/streaming subscriptions have no Graph equivalent in this transport; use Graph change notifications (POST /subscriptions) or delta queries.",
  GetEvents: "Pull notifications: use Graph delta queries (SyncFolderItems is mapped) or change notifications.",
  GetStreamingEvents: "Streaming notifications: use Graph change notifications (webhooks) instead.",
  ResolveNames: "Not mapped yet; Graph equivalents are GET /users?$filter or /me/people, with different matching rules.",
  GetUserAvailability: "Not mapped yet; Graph equivalent is POST /me/calendar/getSchedule.",
  ExpandDL: "Not mapped; Graph equivalent is GET /groups/{id}/members.",
  GetUserOofSettings: "Not mapped; Graph equivalent is GET /me/mailboxSettings/automaticRepliesSetting.",
  SetUserOofSettings: "Not mapped; Graph equivalent is PATCH /me/mailboxSettings.",
  ConvertId: "Not mapped; Graph equivalent is POST /me/translateExchangeIds.",
};

export interface OpsOptions {
  /** Mailbox to act on when not impersonating: undefined = /me (delegated token); a UPN or id for app-only tokens. */
  mailbox?: string;
}

export class Operations {
  private readonly folderKinds = new Map<string, "mail" | "calendar">(); // ewsId -> kind
  private userPath = "/me";
  readonly ids: IdTranslator;

  constructor(private readonly graph: GraphClient, private readonly opts: OpsOptions = {}) {
    this.ids = new IdTranslator(graph, () => this.userPath);
  }

  /** Returns the m:*Response element (without envelope). Throws ProtocolError / EwsError for request-level faults. */
  async handle(req: SoapRequest): Promise<string> {
    this.userPath = req.impersonate ? `/users/${encodeURIComponent(req.impersonate)}` : this.opts.mailbox ? `/users/${encodeURIComponent(this.opts.mailbox)}` : "/me";
    const op = req.op;
    let messages: Msg[];
    switch (op.name) {
      case "FindItem": messages = await this.findItem(op); break;
      case "GetItem": messages = await this.getItem(op); break;
      case "CreateItem": messages = await this.createItem(op); break;
      case "SendItem": messages = await this.sendItem(op); break;
      case "UpdateItem": messages = await this.updateItem(op); break;
      case "DeleteItem": messages = await this.deleteItem(op); break;
      case "MoveItem": messages = await this.moveOrCopy(op, "move"); break;
      case "CopyItem": messages = await this.moveOrCopy(op, "copy"); break;
      case "FindFolder": messages = await this.findFolder(op); break;
      case "GetFolder": messages = await this.getFolder(op); break;
      case "GetAttachment": messages = await this.getAttachment(op); break;
      case "CreateAttachment": messages = await this.createAttachment(op); break;
      case "SyncFolderItems": messages = await this.syncFolderItems(op); break;
      default: {
        const why = NOT_MAPPED[op.name] ?? "This EWS operation is not mapped to Microsoft Graph by ews-graph-transport.";
        throw new UnsupportedOnGraph(op.name, why);
      }
    }
    return x(`m:${op.name}Response`, { "xmlns:m": "http://schemas.microsoft.com/exchange/services/2006/messages", "xmlns:t": "http://schemas.microsoft.com/exchange/services/2006/types" },
      x("m:ResponseMessages", null, messages.map((m) => responseMessage(op.name, m))));
  }

  // ---------------- helpers ----------------

  private async each<T>(inputs: T[], f: (input: T, i: number) => Promise<string[]>): Promise<Msg[]> {
    const out: Msg[] = [];
    for (let i = 0; i < inputs.length; i++) {
      try { out.push({ content: await f(inputs[i], i) }); }
      catch (e) { out.push({ content: [], error: toEwsError(e) }); }
    }
    return out;
  }

  /** Translates every id in one batch; when the batch fails, falls back to one call per id so errors stay per item. */
  private async restIds(ewsIds: string[]): Promise<(string | Error)[]> {
    try { return await this.ids.toRest(ewsIds); }
    catch (batchErr) {
      if (ewsIds.length <= 1) return [batchErr as Error];
      const out: (string | Error)[] = [];
      for (const id of ewsIds) {
        try { out.push((await this.ids.toRest([id]))[0]); } catch (e) { out.push(e as Error); }
      }
      return out;
    }
  }

  private async folder(el: El): Promise<Folder> {
    if (el.name === "DistinguishedFolderId") {
      const id = (el.attr("Id") ?? "").toLowerCase();
      const mbx = el.child("Mailbox")?.childText("EmailAddress");
      if (mbx) this.userPath = `/users/${encodeURIComponent(mbx)}`;
      if (id === "calendar") return { kind: "calendar", path: "/calendar" };
      if (WELL_KNOWN_MAIL.has(id)) return { kind: "mail", seg: id };
      throw new UnsupportedOnGraph(`DistinguishedFolderId:${id}`, "Only mail folders and the default calendar are mapped (contacts, tasks, notes and public folders are not).", "ErrorFolderNotFound");
    }
    if (el.name === "FolderId") {
      const ews = el.attr("Id") ?? "";
      const [rest] = await this.ids.toRest([ews]);
      if (this.folderKinds.get(ews) === "calendar") return { kind: "calendar", path: `/calendars/${enc(rest)}`, ewsId: ews };
      return { kind: "mail", seg: rest, ewsId: ews };
    }
    throw new ProtocolError(`Unexpected folder id element <${el.name}>.`);
  }

  private mailPath(f: Folder): string {
    if (f.kind !== "mail") throw new UnsupportedOnGraph("FindItem:Calendar", "Calendar folders hold events: use FindAppointments(CalendarView); Graph lists events through calendarView.");
    return `${this.userPath}/mailFolders/${enc(f.seg)}`;
  }

  // ---------------- FindItem ----------------

  private async findItem(op: El): Promise<Msg[]> {
    const traversal = op.attr("Traversal") ?? "Shallow";
    if (traversal !== "Shallow") throw new UnsupportedOnGraph(`ItemTraversal.${traversal}`, "Graph does not expose soft-deleted or associated (FAI) items.");
    if (op.child("GroupBy") || op.child("DistinguishedGroupBy")) throw new UnsupportedOnGraph("GroupBy", "Graph has no server-side grouping; group the page locally.");
    if (op.child("QueryString")) throw new UnsupportedOnGraph("QueryString (AQS)", "Graph $search is a different, ranked engine without AQS semantics; use SearchFilter (mapped to $filter) instead.");
    const shape = readShape(op.child("ItemShape"));
    const parents = op.require("ParentFolderIds").children();
    const cal = op.child("CalendarView");
    return this.each(parents, async (p) => {
      const folder = await this.folder(p);
      if (cal || folder.kind === "calendar") {
        if (!cal) throw new UnsupportedOnGraph("FindItem:Calendar:ItemView", "Use FindAppointments(CalendarView); Graph lists events through calendarView.");
        return [await this.calendarView(folder, cal, shape)];
      }
      return [await this.findMessages(folder, op, shape)];
    });
  }

  private async findMessages(folder: Folder, op: El, shape: Shape): Promise<string> {
    const view = op.child("IndexedPageItemView");
    if (!view) throw new UnsupportedOnGraph("FractionalPageItemView/SeekToConditionPageItemView", "Only ItemView (indexed paging) is mapped.");
    if (view.attr("BasePoint") === "End") throw new UnsupportedOnGraph("OffsetBasePoint.End", "Graph pages from the start only; reverse the sort order instead.");
    const max = int(view.attr("MaxEntriesReturned"), 1000);
    const offset = int(view.attr("Offset"), 0);
    if (max > 1000) throw new UnsupportedOnGraph("ItemView.PageSize>1000", "Graph caps $top at 1000 for messages; page through results.");
    const q = translateQuery(op.child("Restriction"), op.child("SortOrder"));
    const mq = messageQuery(shape, false);
    const r = await this.graph.request("GET", this.mailPath(folder) + "/messages", {
      query: { $top: max, $skip: offset || undefined, $count: "true", $select: mq.select.join(","), $expand: mq.expand.join(",") || undefined, $filter: q.filter, $orderby: q.orderBy },
    });
    const items: any[] = r.json?.value ?? [];
    const total: number = r.json?.["@odata.count"] ?? offset + items.length + (r.json?.["@odata.nextLink"] ? 1 : 0);
    const ews = await this.ewsIdsFor(items, mq.select.includes("parentFolderId"));
    const last = offset + items.length >= total;
    return x("m:RootFolder", { IndexedPagingOffset: offset + items.length, TotalItemsInView: total, IncludesLastItemInRange: last },
      x("t:Items", null, items.map((m, k) => messageXml({ msg: m, ewsId: ews.ids[k], ewsParentId: ews.parents[k], q: mq, forBind: false }))));
  }

  /** One translateExchangeIds call for the item ids and their parent folder ids of a page. */
  private async ewsIdsFor(items: any[], parents: boolean): Promise<{ ids: string[]; parents: (string | undefined)[] }> {
    const ask = items.map((m) => m.id as string);
    const parentIds = parents ? items.map((m) => m.parentFolderId as string | undefined) : [];
    const all = await this.ids.toEws([...ask, ...parentIds.filter((p): p is string => !!p)]);
    const ids = all.slice(0, ask.length);
    let k = ask.length;
    return { ids, parents: parentIds.map((p) => (p ? all[k++] : undefined)) };
  }

  private async calendarView(folder: Folder, cal: El, shape: Shape): Promise<string> {
    const path = folder.kind === "calendar" ? folder.path : null;
    if (!path) throw new UnsupportedOnGraph("CalendarView:MailFolder", "CalendarView applies to calendar folders only.");
    const start = cal.attr("StartDate"), end = cal.attr("EndDate");
    if (!start || !end) throw new ProtocolError("CalendarView needs StartDate and EndDate.");
    const max = int(cal.attr("MaxEntriesReturned"), Infinity);
    const events = await this.graph.getAll(this.userPath + path + "/calendarView", {
      startDateTime: isoUtc(start), endDateTime: isoUtc(end), $orderby: "start/dateTime", $top: Math.min(Number.isFinite(max) ? max + 1 : 100, 1000),
      $select: shape.base === "IdOnly" && shape.additional.length === 0 ? "id,changeKey" : EVENT_SELECT,
    }, [UTC], Number.isFinite(max) ? max + 1 : Infinity);
    if (events.length > max)
      throw new EwsError("ErrorCalendarViewRangeTooBig", "The calendar view range has more items than MaxEntriesReturned allows.");
    // Graph orders by start only; EWS breaks ties by storage order, which on Graph is the id order of creation
    const ews = await this.ids.toEws(events.map((e) => e.id));
    const parent = folder.ewsId;
    return x("m:RootFolder", { TotalItemsInView: events.length, IncludesLastItemInRange: true },
      x("t:Items", null, events.map((e, k) => (shape.base === "IdOnly" && shape.additional.length === 0
        ? x("t:CalendarItem", null, itemId(ews[k], e.changeKey))
        : eventXml(e, ews[k], parent, false)))));
  }

  // ---------------- GetItem ----------------

  private async getItem(op: El): Promise<Msg[]> {
    const shape = readShape(op.child("ItemShape"));
    const idEls = op.require("ItemIds").children();
    for (const e of idEls) if (e.name !== "ItemId") throw new UnsupportedOnGraph(`GetItem:${e.name}`, "Occurrence and recurring-master ids are not mapped.");
    const ewsIds = idEls.map((e) => e.attr("Id") ?? "");
    const rest = await this.restIds(ewsIds);
    return this.each(idEls, async (_e, i) => {
      const id = rest[i];
      if (id instanceof Error) throw id;
      return [await this.bindOne(id, ewsIds[i], shape)];
    });
  }

  private async bindOne(restId: string, ewsId: string, shape: Shape): Promise<string> {
    const mq = messageQuery(shape, true);
    const wantsBody = !mq.idOnly || shape.additional.includes("item:Body");
    const prefer = shape.bodyType === "Text" ? [TEXT_BODY] : [];
    let msg: any;
    try {
      msg = (await this.graph.request("GET", `${this.userPath}/messages/${enc(restId)}`, {
        query: { $select: mq.select.concat(wantsBody && !mq.select.includes("body") ? ["body"] : []).join(","), $expand: mq.expand.join(",") || undefined }, prefer,
      })).json;
    } catch (e) {
      if (e instanceof GraphHttpError && e.status === 404) return this.bindEvent(restId, ewsId, shape, e);
      throw e;
    }
    let body: { type: "HTML" | "Text"; content: string } | undefined;
    if (wantsBody && msg.body) {
      body = { type: msg.body.contentType === "text" ? "Text" : "HTML", content: msg.body.content ?? "" };
      // EWS BodyType Best returns the stored format; Graph returns HTML unless asked. PidTagNativeBody 1 = plain text.
      if ((!shape.bodyType || shape.bodyType === "Best") && extProp(msg, NATIVE_BODY_PROP) === "1" && body.type === "HTML") {
        const t = (await this.graph.request("GET", `${this.userPath}/messages/${enc(restId)}`, { query: { $select: "body" }, prefer: [TEXT_BODY] })).json;
        body = { type: "Text", content: t.body?.content ?? "" };
      }
    }
    const parent = msg.parentFolderId ? (await this.ids.toEws([msg.parentFolderId]))[0] : undefined;
    return x("m:Items", null, messageXml({ msg, ewsId, ewsParentId: parent, q: mq, forBind: true, body }));
  }

  private async bindEvent(restId: string, ewsId: string, shape: Shape, notFound: GraphHttpError): Promise<string> {
    let ev: any;
    try {
      ev = (await this.graph.request("GET", `${this.userPath}/events/${enc(restId)}`, { query: { $select: EVENT_SELECT + ",body" }, prefer: [UTC, ...(shape.bodyType === "Text" ? [TEXT_BODY] : [])] })).json;
    } catch (e) {
      if (e instanceof GraphHttpError && e.status === 404) throw notFound;
      throw e;
    }
    return x("m:Items", null, eventXml(ev, ewsId, undefined, shape.base !== "IdOnly" || shape.additional.includes("item:Body")));
  }

  // ---------------- CreateItem / SendItem ----------------

  private async createItem(op: El): Promise<Msg[]> {
    const disposition = op.attr("MessageDisposition") ?? "SaveOnly";
    const savedEl = op.child("SavedItemFolderId")?.children()[0];
    const saved = savedEl ? await this.folder(savedEl) : undefined;
    return this.each(op.require("Items").children(), async (item) => {
      if (item.name !== "Message")
        throw new UnsupportedOnGraph(`CreateItem:${item.name}`, item.name === "CalendarItem"
          ? "Creating appointments is not mapped yet (Graph: POST /me/events)." : "Only messages are mapped.");
      const msg = toGraphMessage(item);
      switch (disposition) {
        case "SendOnly":
        case "SendAndSaveCopy": {
          if (disposition === "SendAndSaveCopy" && saved && !(saved.kind === "mail" && saved.seg === "sentitems"))
            throw new UnsupportedOnGraph("SendAndSaveCopy:SavedItemFolderId", "Graph saves sent mail to Sent Items only; move it afterwards.");
          await this.graph.request("POST", this.userPath + "/sendMail", { body: { message: msg, saveToSentItems: disposition === "SendAndSaveCopy" } });
          return [x("m:Items", null)];
        }
        case "SaveOnly": {
          const target = saved ? this.mailPath(saved) : `${this.userPath}/mailFolders/drafts`;
          const created = (await this.graph.request("POST", target + "/messages", { body: msg })).json;
          const [ews] = await this.ids.toEws([created.id]);
          let atts = "";
          if (msg.attachments?.length) {
            // echo attachment ids, or ews-javascript-api / the EWS Managed API re-upload them with CreateAttachment
            const list = (await this.graph.request("GET", `${this.userPath}/messages/${enc(created.id)}/attachments`, { query: { $select: "id,name" } })).json?.value ?? [];
            atts = x("t:Attachments", null, list.map((a: any) => x("t:FileAttachment", null,
              x("t:AttachmentId", { Id: encodeAttachmentId(created.id, a.id), RootItemId: ews, RootItemChangeKey: created.changeKey }))));
          }
          return [x("m:Items", null, x("t:Message", null, itemId(ews, created.changeKey), atts || undefined))];
        }
        default:
          throw new ProtocolError(`MessageDisposition ${disposition} is invalid.`);
      }
    });
  }

  private async sendItem(op: El): Promise<Msg[]> {
    // EmailMessage.Send() = SaveItemToFolder="false". Graph /send always files a copy, so set MAPI
    // PidTagDeleteAfterSubmit (0x0E01) first: Exchange then deletes the message after submission instead.
    const keepCopy = op.attr("SaveItemToFolder") !== "false";
    const savedEl = op.child("SavedItemFolderId")?.children()[0];
    if (savedEl && !(savedEl.name === "DistinguishedFolderId" && savedEl.attr("Id") === "sentitems"))
      throw new UnsupportedOnGraph("SendItem:SavedItemFolderId", "Graph saves sent mail to Sent Items only; move it afterwards.");
    const idEls = op.require("ItemIds").children();
    const rest = await this.restIds(idEls.map((e) => e.attr("Id") ?? ""));
    return this.each(idEls, async (_e, i) => {
      const id = rest[i];
      if (id instanceof Error) throw id;
      if (!keepCopy)
        await this.graph.request("PATCH", `${this.userPath}/messages/${enc(id)}`, { body: { singleValueExtendedProperties: [{ id: DELETE_AFTER_SUBMIT, value: "true" }] } });
      await this.graph.request("POST", `${this.userPath}/messages/${enc(id)}/send`);
      return [];
    });
  }

  // ---------------- UpdateItem ----------------

  private async updateItem(op: El): Promise<Msg[]> {
    const conflict = op.attr("ConflictResolution") ?? "AutoResolve";
    if (conflict === "NeverOverwrite")
      throw new UnsupportedOnGraph("ConflictResolutionMode.NeverOverwrite", "Change-key conflict checks are not mapped; use AutoResolve or AlwaysOverwrite.");
    if (op.attr("SendMeetingInvitationsOrCancellations")) {
      // only meaningful for calendar items; harmless for messages
    }
    const disposition = op.attr("MessageDisposition") ?? "SaveOnly";
    const changes = op.require("ItemChanges").children("ItemChange");
    const rest = await this.restIds(changes.map((c) => c.require("ItemId").attr("Id") ?? ""));
    return this.each(changes, async (change, i) => {
      const id = rest[i];
      if (id instanceof Error) throw id;
      const patch: Record<string, unknown> = {};
      for (const u of change.require("Updates").children()) {
        const uri = u.child("FieldURI")?.attr("FieldURI");
        if (!uri) throw new UnsupportedOnGraph(`UpdateItem:${u.children()[0]?.name ?? "path"}`, "Only FieldURI updates are mapped.");
        if (u.name === "SetItemField") {
          const payload = u.children()[1];
          if (!payload) throw new ProtocolError("SetItemField without a value.");
          Object.assign(patch, fieldPatch(uri, payload));
        } else if (u.name === "DeleteItemField" && uri === "item:Categories") patch.categories = [];
        else throw new UnsupportedOnGraph(`UpdateItem:${u.name}:${uri}`, "Only SetItemField (and DeleteItemField on categories) is mapped.");
      }
      const updated = (await this.graph.request("PATCH", `${this.userPath}/messages/${enc(id)}`, { body: patch })).json;
      if (disposition === "SendAndSaveCopy" || disposition === "SendOnly") {
        await this.graph.request("POST", `${this.userPath}/messages/${enc(id)}/send`);
        return [x("m:Items", null), x("m:ConflictResults", null, xt("t:Count", 0))];
      }
      const [ews] = await this.ids.toEws([updated.id]);
      return [x("m:Items", null, x("t:Message", null, itemId(ews, updated.changeKey))), x("m:ConflictResults", null, xt("t:Count", 0))];
    });
  }

  // ---------------- DeleteItem / MoveItem / CopyItem ----------------

  private async deleteItem(op: El): Promise<Msg[]> {
    const mode = op.attr("DeleteType") ?? "MoveToDeletedItems";
    const idEls = op.require("ItemIds").children();
    const rest = await this.restIds(idEls.map((e) => e.attr("Id") ?? ""));
    return this.each(idEls, async (_e, i) => {
      const id = rest[i];
      if (id instanceof Error) throw id;
      const base = `${this.userPath}/messages/${enc(id)}`;
      switch (mode) {
        case "HardDelete": await this.graph.request("POST", base + "/permanentDelete"); break;
        case "SoftDelete": await this.graph.request("DELETE", base); break; // Graph DELETE = Recoverable Items, like EWS SoftDelete
        case "MoveToDeletedItems": await this.graph.request("POST", base + "/move", { body: { destinationId: "deleteditems" } }); break;
        default: throw new ProtocolError(`DeleteType ${mode} is invalid.`);
      }
      return [];
    });
  }

  private async moveOrCopy(op: El, verb: "move" | "copy"): Promise<Msg[]> {
    const to = await this.folder(op.require("ToFolderId").children()[0]);
    if (to.kind !== "mail") throw new UnsupportedOnGraph(`${verb}:Calendar`, "Messages can only be moved to mail folders.");
    const idEls = op.require("ItemIds").children();
    const rest = await this.restIds(idEls.map((e) => e.attr("Id") ?? ""));
    return this.each(idEls, async (_e, i) => {
      const id = rest[i];
      if (id instanceof Error) throw id;
      const moved = (await this.graph.request("POST", `${this.userPath}/messages/${enc(id)}/${verb}`, { body: { destinationId: to.seg } })).json;
      const [ews] = await this.ids.toEws([moved.id]);
      return [x("m:Items", null, x("t:Message", null, itemId(ews, moved.changeKey)))];
    });
  }

  // ---------------- folders ----------------

  private async getFolder(op: El): Promise<Msg[]> {
    const idOnly = readShape(op.child("FolderShape")).base === "IdOnly";
    return this.each(op.require("FolderIds").children(), async (el) => {
      const f = await this.folder(el);
      if (f.kind === "calendar") {
        const c = (await this.graph.request("GET", this.userPath + f.path)).json;
        const [ews] = f.ewsId ? [f.ewsId] : await this.ids.toEws([c.id]);
        this.folderKinds.set(ews, "calendar");
        return [x("m:Folders", null, folderXml(c, ews, undefined, true, idOnly))];
      }
      let g: any;
      try { g = (await this.graph.request("GET", `${this.userPath}/mailFolders/${enc(f.seg)}`)).json; }
      catch (e) {
        if (!(e instanceof GraphHttpError && e.status === 404 && f.ewsId)) throw e;
        const c = (await this.graph.request("GET", `${this.userPath}/calendars/${enc(f.seg)}`)).json; // a FolderId can name a calendar
        this.folderKinds.set(f.ewsId, "calendar");
        return [x("m:Folders", null, folderXml(c, f.ewsId, undefined, true, idOnly))];
      }
      const [ews, parent] = await this.ids.toEws([g.id, ...(g.parentFolderId ? [g.parentFolderId] : [])]);
      this.folderKinds.set(ews, "mail");
      return [x("m:Folders", null, folderXml(g, ews, parent, false, idOnly))];
    });
  }

  private async findFolder(op: El): Promise<Msg[]> {
    const idOnly = readShape(op.child("FolderShape")).base === "IdOnly";
    const deep = op.attr("Traversal") === "Deep";
    if (op.attr("Traversal") === "SoftDeleted") throw new UnsupportedOnGraph("FolderTraversal.SoftDeleted", "Graph does not list soft-deleted folders.");
    const view = op.child("IndexedPageFolderView");
    const max = int(view?.attr("MaxEntriesReturned"), Infinity);
    const offset = int(view?.attr("Offset"), 0);
    let nameEq: string | undefined;
    const r = op.child("Restriction")?.children()[0];
    if (r) {
      const uri = r.child("FieldURI")?.attr("FieldURI");
      if (r.name !== "IsEqualTo" || uri !== "folder:DisplayName")
        throw new UnsupportedOnGraph(`FindFolder:Restriction:${r.name}:${uri ?? "?"}`, "Only IsEqualTo(FolderSchema.DisplayName) is mapped for folders.", "ErrorUnsupportedQueryFilter");
      nameEq = r.child("FieldURIOrConstant")?.child("Constant")?.attr("Value") ?? "";
    }
    return this.each(op.require("ParentFolderIds").children(), async (el) => {
      const parent = await this.folder(el);
      if (parent.kind !== "mail") throw new UnsupportedOnGraph("FindFolder:Calendar", "Calendars have no child folders on Graph.");
      const base = `${this.userPath}/mailFolders/${enc(parent.seg)}`;
      let all: any[];
      if (!deep) {
        all = await this.graph.getAll(base + "/childFolders", { $top: 100, $filter: nameEq === undefined ? undefined : `displayName eq ${quote(nameEq)}` });
      } else {
        // Graph has no deep traversal for mailFolders: walk the tree depth-first (EWS order), filter by name locally
        all = await this.walk(base);
        if (nameEq !== undefined) all = all.filter((f) => String(f.displayName).toLowerCase() === nameEq!.toLowerCase());
      }
      const page = all.slice(offset, Number.isFinite(max) ? offset + max : undefined);
      const ewsAll = await this.ids.toEws([...page.map((f) => f.id), ...page.map((f) => f.parentFolderId).filter(Boolean)]);
      let k = page.length;
      const last = offset + page.length >= all.length;
      for (let i = 0; i < page.length; i++) this.folderKinds.set(ewsAll[i], "mail");
      return [x("m:RootFolder", { IndexedPagingOffset: last ? undefined : offset + page.length, TotalItemsInView: all.length, IncludesLastItemInRange: last },
        x("t:Folders", null, page.map((f, i) => folderXml(f, ewsAll[i], f.parentFolderId ? ewsAll[k++] : undefined, false, idOnly))))];
    });
  }

  private async walk(folderPath: string): Promise<any[]> {
    const out: any[] = [];
    const children = await this.graph.getAll(folderPath + "/childFolders", { $top: 100 });
    for (const c of children) {
      out.push(c);
      if ((c.childFolderCount ?? 1) > 0) out.push(...(await this.walk(`${this.userPath}/mailFolders/${enc(c.id)}`)));
    }
    return out;
  }

  // ---------------- attachments ----------------

  private async getAttachment(op: El): Promise<Msg[]> {
    if (op.child("AttachmentShape")?.child("AdditionalProperties")) throw new UnsupportedOnGraph("AttachmentShape", "Attachment property shapes are not mapped.");
    return this.each(op.require("AttachmentIds").children(), async (el) => {
      const id = decodeAttachmentId(el.attr("Id") ?? "");
      if (!id) throw new EwsError("ErrorInvalidIdMalformed", "This attachment id was not issued by ews-graph-transport (EWS attachment ids cannot be translated); re-read the item to get current attachment ids.");
      const a = (await this.graph.request("GET", `${this.userPath}/messages/${enc(id.message)}/attachments/${enc(id.attachment)}`)).json;
      if (a["@odata.type"] && !/fileAttachment$/.test(a["@odata.type"])) throw new UnsupportedOnGraph("ItemAttachment", "Only file attachments are mapped.");
      return [x("m:Attachments", null, attachmentXml(id.message, a, true))];
    });
  }

  private async createAttachment(op: El): Promise<Msg[]> {
    const parentEws = op.require("ParentItemId").attr("Id") ?? "";
    const [parent] = await this.ids.toRest([parentEws]);
    return this.each(op.require("Attachments").children(), async (el) => {
      if (el.name !== "FileAttachment") throw new UnsupportedOnGraph(`CreateAttachment:${el.name}`, "Only file attachments are mapped.");
      const body = fileAttachment(el);
      const created = (await this.graph.request("POST", `${this.userPath}/messages/${enc(parent)}/attachments`, { body })).json;
      const ck = (await this.graph.request("GET", `${this.userPath}/messages/${enc(parent)}`, { query: { $select: "changeKey" } })).json?.changeKey;
      return [x("m:Attachments", null, x("t:FileAttachment", null,
        x("t:AttachmentId", { Id: encodeAttachmentId(parent, created.id), RootItemId: parentEws, RootItemChangeKey: ck })))];
    });
  }

  // ---------------- SyncFolderItems ----------------

  private async syncFolderItems(op: El): Promise<Msg[]> {
    const shape = readShape(op.child("ItemShape"));
    const folder = await this.folder(op.require("SyncFolderId").children()[0]);
    if (folder.kind !== "mail") throw new UnsupportedOnGraph("SyncFolderItems:Calendar", "Calendar sync is not mapped yet (Graph: /me/calendarView/delta).");
    if ((op.child("Ignore")?.children().length ?? 0) > 0) throw new UnsupportedOnGraph("SyncFolderItems:IgnoredItemIds", "Graph delta has no ignore list; filter the changes yourself.");
    const scope = op.childText("SyncScope");
    if (scope && scope !== "NormalItems") throw new UnsupportedOnGraph(`SyncFolderItemsScope.${scope}`, "Graph delta does not return associated (FAI) items.");
    const max = int(op.childText("MaxChangesReturned"), 512);
    if (max < 1 || max > 512) throw new EwsError("ErrorInvalidRequest", "MaxChangesReturned must be between 1 and 512.");
    const state = decodeSyncState(op.childText("SyncState"));
    if (state === "foreign")
      return [{ content: [], error: { code: "ErrorInvalidSyncStateData", text: "This sync state was issued by EWS (or is corrupt). Graph cannot resume it: start a new sync with syncState = null once after migrating." } }];
    const mq = shape.base === "IdOnly" && shape.additional.length === 0
      ? { ...messageQuery(shape, false), select: ["id", "changeKey"] }
      : messageQuery(shape, false);
    const select = [...new Set([...mq.select, "createdDateTime"])];
    const prefer = [`odata.maxpagesize=${max}`];
    const r = state
      ? await this.graph.request("GET", state.link, { prefer })
      : await this.graph.request("GET", this.mailPath(folder) + "/messages/delta", { query: { $select: select.join(",") }, prefer });
    const values: any[] = r.json?.value ?? [];
    const initial = state?.initial ?? true;
    const watermark = state?.watermark ?? 0;
    const ews = await this.ewsIdsFor(values, mq.select.includes("parentFolderId"));
    let newWatermark = watermark;
    const changes = values.map((v, k) => {
      if (v["@removed"]) return x("t:Delete", null, x("t:ItemId", { Id: ews.ids[k] }));
      const created = Date.parse(v.createdDateTime ?? "") || 0;
      newWatermark = Math.max(newWatermark, created);
      const tag = initial || created > watermark ? "t:Create" : "t:Update";
      return x(tag, null, messageXml({ msg: v, ewsId: ews.ids[k], ewsParentId: ews.parents[k], q: mq, forBind: false }));
    });
    const next = r.json?.["@odata.nextLink"];
    const link = next ?? r.json?.["@odata.deltaLink"];
    if (!link) throw new EwsError("ErrorInvalidSyncStateData", "Graph delta returned neither nextLink nor deltaLink.");
    return [{ content: [
      xt("m:SyncState", encodeSyncState({ link, watermark: newWatermark, initial: initial && !!next })),
      xt("m:IncludesLastItemInRange", !next),
      x("m:Changes", null, changes),
    ] }];
  }
}

// ---------------- request element -> Graph JSON ----------------

const MESSAGE_ELEMENTS = new Set(["Subject", "Body", "ToRecipients", "CcRecipients", "BccRecipients", "Importance", "Categories", "Attachments", "From", "ReplyTo", "IsRead", "IsReadReceiptRequested", "IsDeliveryReceiptRequested", "Sensitivity", "ItemClass"]);

function toGraphMessage(m: El): any {
  const out: any = {};
  for (const c of m.children()) {
    if (!MESSAGE_ELEMENTS.has(c.name)) throw new UnsupportedOnGraph(`CreateItem:Message.${c.name}`, "This message property is not mapped; refusing rather than dropping it silently.");
    switch (c.name) {
      case "Subject": out.subject = c.text; break;
      case "Body": out.body = { contentType: c.attr("BodyType") === "Text" ? "text" : "html", content: c.text }; break;
      case "ToRecipients": out.toRecipients = recipients(c); break;
      case "CcRecipients": out.ccRecipients = recipients(c); break;
      case "BccRecipients": out.bccRecipients = recipients(c); break;
      case "ReplyTo": out.replyTo = recipients(c); break;
      case "From": out.from = recipients(c)[0]; break;
      case "Importance": out.importance = c.text.toLowerCase(); break;
      case "Categories": out.categories = c.children("String").map((s) => s.text); break;
      case "IsRead": out.isRead = c.text === "true"; break;
      case "IsReadReceiptRequested": out.isReadReceiptRequested = c.text === "true"; break;
      case "IsDeliveryReceiptRequested": out.isDeliveryReceiptRequested = c.text === "true"; break;
      case "Sensitivity":
        if (c.text !== "Normal") throw new UnsupportedOnGraph("CreateItem:Message.Sensitivity", "Graph messages have no sensitivity property (MAPI PidTagSensitivity only).");
        break;
      case "ItemClass":
        if (c.text !== "IPM.Note") throw new UnsupportedOnGraph(`CreateItem:ItemClass=${c.text}`, "Only IPM.Note messages are mapped.");
        break;
      case "Attachments":
        out.attachments = c.children().map((a) => {
          if (a.name !== "FileAttachment") throw new UnsupportedOnGraph(`CreateItem:${a.name}`, "Only file attachments are mapped.");
          return fileAttachment(a);
        });
        break;
    }
  }
  return out;
}

function recipients(c: El): any[] {
  return c.children("Mailbox").map((mb) => {
    const address = mb.childText("EmailAddress");
    if (!address) throw new EwsError("ErrorInvalidRecipients", "Recipient without EmailAddress (Graph cannot resolve display names or ItemId recipients).");
    const name = mb.childText("Name");
    return { emailAddress: name ? { name, address } : { address } };
  });
}

function fileAttachment(a: El): any {
  const name = a.childText("Name") ?? "";
  const content = a.childText("Content");
  if (content === undefined) throw new EwsError("ErrorInvalidRequest", "FileAttachment without Content.");
  if (Buffer.byteLength(content, "base64") > 3 * 1024 * 1024)
    throw new UnsupportedOnGraph("FileAttachment>3MB", "Graph needs an upload session for attachments over 3 MB; not mapped yet.", "ErrorAttachmentSizeLimitExceeded");
  // no ContentType from the client: leave it to the server, as EWS does (no guessing from the extension)
  const out: any = { "@odata.type": "#microsoft.graph.fileAttachment", name, contentBytes: content };
  const ct = a.childText("ContentType");
  if (ct) out.contentType = ct;
  if (a.childText("IsInline") === "true") out.isInline = true;
  const cid = a.childText("ContentId");
  if (cid) out.contentId = cid;
  return out;
}

const FIELD_PATCH: Record<string, (v: El) => Record<string, unknown>> = {
  "message:IsRead": (v) => ({ isRead: v.childText("IsRead") === "true" }),
  "item:Subject": (v) => ({ subject: v.childText("Subject") ?? "" }),
  "item:Importance": (v) => ({ importance: (v.childText("Importance") ?? "Normal").toLowerCase() }),
  "item:Categories": (v) => ({ categories: v.child("Categories")?.children("String").map((s) => s.text) ?? [] }),
  "item:Body": (v) => { const b = v.require("Body"); return { body: { contentType: b.attr("BodyType") === "Text" ? "text" : "html", content: b.text } }; },
  "message:ToRecipients": (v) => ({ toRecipients: recipients(v.require("ToRecipients")) }),
  "message:CcRecipients": (v) => ({ ccRecipients: recipients(v.require("CcRecipients")) }),
  "message:BccRecipients": (v) => ({ bccRecipients: recipients(v.require("BccRecipients")) }),
  "message:IsReadReceiptRequested": (v) => ({ isReadReceiptRequested: v.childText("IsReadReceiptRequested") === "true" }),
};

function fieldPatch(uri: string, payload: El): Record<string, unknown> {
  if (payload.name !== "Message" && payload.name !== "Item")
    throw new UnsupportedOnGraph(`UpdateItem:${payload.name}`, payload.name === "CalendarItem" ? "Updating appointments is not mapped yet (Graph: PATCH /me/events/{id})." : "Only message updates are mapped.");
  const f = FIELD_PATCH[uri];
  if (!f) throw new UnsupportedOnGraph(`UpdateItem:SetItemField:${uri}`, "No exact Graph property for this field is mapped.");
  return f(payload);
}

// ---------------- small utils ----------------

function responseMessage(op: string, m: Msg): string {
  const tag = `m:${op}ResponseMessage`;
  if (m.error) return x(tag, { ResponseClass: "Error" }, xt("m:MessageText", m.error.text), xt("m:ResponseCode", m.error.code), xt("m:DescriptiveLinkKey", 0));
  return x(tag, { ResponseClass: "Success" }, xt("m:ResponseCode", "NoError"), m.content);
}

function toEwsError(e: unknown): { code: string; text: string } {
  if (e instanceof EwsError) return { code: e.code, text: e.message };
  if (e instanceof GraphHttpError) return { code: ewsCodeForGraph(e.status, e.code), text: `${e.message} (Graph ${e.status} ${e.code})` };
  if (e instanceof ProtocolError) return { code: "ErrorInvalidRequest", text: e.message };
  throw e;
}

function enc(s: string): string {
  return encodeURIComponent(s);
}

function int(v: string | undefined, dflt: number): number {
  if (v === undefined || v === "") return dflt;
  const n = parseInt(v, 10);
  return Number.isNaN(n) ? dflt : n;
}

function isoUtc(s: string): string {
  const t = Date.parse(/[zZ]|[+-]\d\d:?\d\d$/.test(s) ? s : s + "Z");
  if (Number.isNaN(t)) throw new ProtocolError(`'${s}' is not a date.`);
  return new Date(t).toISOString().replace(/\.\d{3}Z$/, "Z");
}
