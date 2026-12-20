using Microsoft.Exchange.WebServices.Data;
using Microsoft.Graph.Users.Item.Messages.Item.Move;
using Microsoft.Graph.Users.Item.SendMail;
using G = Microsoft.Graph.Models;

namespace EwsGraph.Compat.Graph;

internal sealed partial class GraphGateway
{
    private TimeZoneInfo Zone => _service.TimeZone;

    private string FolderToEws(string restFolderId) => ToEws(restFolderId);

    // ---------- FindItems ----------
    public FindItemsResults<Item> FindItems(FolderId folder, SearchFilter? filter, ItemView view)
    {
        if (IsCalendar(folder))
            throw new GraphUnsupportedException("FindItems:Calendar", "Use CalendarFolder.FindAppointments(CalendarView); Graph lists events through calendarView.");
        if (view.Traversal != ItemTraversal.Shallow)
            throw new GraphUnsupportedException("ItemTraversal." + view.Traversal, "Graph does not expose soft-deleted or associated (FAI) items.");
        if (view.OffsetBasePoint == OffsetBasePoint.End)
            throw new GraphUnsupportedException("OffsetBasePoint.End", "Graph pages from the start only; reverse the sort order instead.");
        if (view.PageSize > 1000)
            throw new GraphUnsupportedException("ItemView.PageSize>1000", "Graph caps $top at 1000 for messages; page through results.");

        var q = ODataTranslator.Translate(filter, view.OrderBy, Zone);
        var set = view.PropertySet ?? PropertySet.FirstClassProperties;
        var (select, expand, text) = Mapping.MessageQuery(set, forBind: false);
        var seg = FolderSegment(folder);
        var resp = Run(() => User.MailFolders[seg].Messages.GetAsync(rc =>
        {
            rc.QueryParameters.Top = view.PageSize;
            if (view.Offset > 0) rc.QueryParameters.Skip = view.Offset;
            rc.QueryParameters.Count = true;
            rc.QueryParameters.Select = select;
            if (expand.Length > 0) rc.QueryParameters.Expand = expand;
            if (q.Filter is not null) rc.QueryParameters.Filter = q.Filter;
            if (q.OrderBy is not null) rc.QueryParameters.Orderby = q.OrderBy.Split(',');
            if (text) rc.Headers.Add("Prefer", "outlook.body-content-type=\"text\"");
        }));
        var messages = resp?.Value ?? new List<G.Message>();
        var total = (int)(resp?.OdataCount ?? messages.Count);
        var items = MaterializeMessages(messages, select.ToHashSet()).Cast<Item>().ToList();
        var end = view.Offset + items.Count;
        var more = end < total;
        return new FindItemsResults<Item>(items, total, more, more ? end : null);
    }

    private List<EmailMessage> MaterializeMessages(IReadOnlyList<G.Message> messages, IReadOnlySet<string> selected)
    {
        // one translateExchangeIds batch per page: message ids + parent folder ids + expanded attachment ids
        var batch = messages.Select(m => m.Id!).ToList();
        if (selected.Contains("parentFolderId")) batch.AddRange(messages.Where(m => m.ParentFolderId is not null).Select(m => m.ParentFolderId!));
        batch.AddRange(messages.SelectMany(m => m.Attachments ?? new()).Select(a => a.Id!));
        ToEws(batch);
        var ewsIds = ToEws(messages.Select(m => m.Id!).ToList());
        var list = new List<EmailMessage>(messages.Count);
        for (var k = 0; k < messages.Count; k++)
        {
            var m = EmailMessage.Existing(_service);
            Mapping.Fill(m, messages[k], ewsIds[k], selected, Zone, FolderToEws);
            if (messages[k].Attachments is { } atts) m.LoadAttachments(MapAttachments(m, atts));
            m.ClearDirty();
            list.Add(m);
        }
        return list;
    }

    private IEnumerable<Attachment> MapAttachments(Item owner, List<G.Attachment> atts)
    {
        var ids = ToEws(atts.Select(a => a.Id!).ToList());
        return atts.Select((a, k) =>
        {
            if (a is not G.FileAttachment && a.OdataType != "#microsoft.graph.fileAttachment")
                throw new GraphUnsupportedException("Attachment:" + a.OdataType, "Item and reference attachments are not mapped by the shim yet.");
            return (Attachment)new FileAttachment(owner)
            {
                Id = ids[k], Name = a.Name, ContentType = a.ContentType, IsInline = a.IsInline ?? false,
                LastModifiedTime = Mapping.ToService(a.LastModifiedDateTime, Zone),
            }.WithSize(a.Size ?? 0);
        });
    }

    // ---------- Bind / Load ----------
    public T BindItem<T>(ItemId id, PropertySet set) where T : Item
    {
        if (typeof(T) == typeof(Appointment)) return (T)(Item)BindAppointment(id, set);
        var item = EmailMessage.Existing(_service);
        item.Id = id;
        LoadItem(item, set);
        return item as T ?? throw new ServiceLocalException($"The item type returned by the service (EmailMessage) isn't compatible with the requested item type ({typeof(T).Name}).");
    }

    public void LoadItem(Item item, PropertySet set)
    {
        if (item is not EmailMessage m) throw new GraphUnsupportedException("Load:" + item.GetType().Name, "Only EmailMessage.Load is mapped; bind appointments with Appointment.Bind.");
        var (select, expand, text) = Mapping.MessageQuery(set, forBind: true);
        var rest = ToRest(item.Id.UniqueId);
        var g = Run(() => User.Messages[rest].GetAsync(rc =>
        {
            rc.QueryParameters.Select = select;
            if (expand.Length > 0) rc.QueryParameters.Expand = expand;
            if (text) rc.Headers.Add("Prefer", "outlook.body-content-type=\"text\"");
        }))!;
        // EWS default body type is "Best" (the stored format); Graph defaults to HTML. If the message is stored as
        // plain text, fetch the body again as text so call sites see what EWS returned.
        if (!text && select.Contains("body") && set.RequestedBodyType is null or BodyType.Best && Mapping.NativeBody(g) == 1)
        {
            var plain = Run(() => User.Messages[rest].GetAsync(rc =>
            {
                rc.QueryParameters.Select = new[] { "body" };
                rc.Headers.Add("Prefer", "outlook.body-content-type=\"text\"");
            }))!;
            g.Body = plain.Body;
        }
        var batch2 = new List<string>();
        if (select.Contains("parentFolderId") && g.ParentFolderId is not null) batch2.Add(g.ParentFolderId);
        batch2.AddRange((g.Attachments ?? new()).Select(a => a.Id!));
        if (batch2.Count > 0) ToEws(batch2); // one call for folder + attachment ids
        Mapping.Fill(m, g, item.Id.UniqueId, select.ToHashSet(), Zone, FolderToEws);
        if (g.Attachments is { } atts) m.LoadAttachments(MapAttachments(m, atts));
        m.ClearDirty();
    }

    private Appointment BindAppointment(ItemId id, PropertySet set)
    {
        var rest = ToRest(id.UniqueId);
        var e = Run(() => User.Events[rest].GetAsync(rc => rc.QueryParameters.Select = EventSelect))!;
        return MapEvent(e, id.UniqueId);
    }

    internal static readonly string[] EventSelect = { "id", "changeKey", "subject", "start", "end", "location", "isAllDay", "organizer", "createdDateTime", "hasAttachments", "importance" };

    internal Appointment MapEvent(G.Event e, string ewsId)
    {
        var a = Appointment.Existing(_service);
        a.Id = new ItemId(ewsId, e.ChangeKey);
        a.SetLoaded(ItemSchema.Subject, e.Subject ?? "");
        a.SetLoaded(AppointmentSchema.Start, EventTime(e.Start));
        a.SetLoaded(AppointmentSchema.End, EventTime(e.End));
        a.SetLoaded(AppointmentSchema.Location, e.Location?.DisplayName ?? "");
        a.SetLoaded(AppointmentSchema.IsAllDayEvent, e.IsAllDay ?? false);
        a.SetLoaded(AppointmentSchema.Organizer, Mapping.Address(e.Organizer));
        a.SetLoaded(ItemSchema.DateTimeCreated, Mapping.ToService(e.CreatedDateTime, Zone));
        a.SetLoaded(ItemSchema.HasAttachments, e.HasAttachments ?? false);
        a.SetLoaded(ItemSchema.Importance, Mapping.Importance(e.Importance));
        a.ClearDirty();
        return a;
    }

    private DateTime EventTime(G.DateTimeTimeZone? t)
    {
        if (t?.DateTime is null) return default;
        // calendarView is requested with Prefer: outlook.timezone="UTC", so values are UTC wall-clock times
        if (!string.Equals(t.TimeZone, "UTC", StringComparison.OrdinalIgnoreCase))
            throw new ServiceLocalException($"Unexpected event time zone '{t.TimeZone}' (the shim asks Graph for UTC).");
        var utc = DateTime.SpecifyKind(DateTime.Parse(t.DateTime, System.Globalization.CultureInfo.InvariantCulture), DateTimeKind.Utc);
        return Mapping.ToService(new DateTimeOffset(utc), Zone);
    }

    // ---------- create / send ----------
    public void SaveDraft(EmailMessage m, FolderId folder)
    {
        var g = Mapping.ToGraph(m, includeAttachments: true);
        var seg = FolderSegment(folder);
        var created = Run(() => User.MailFolders[seg].Messages.PostAsync(g))!;
        AdoptCreated(m, created);
    }

    private void AdoptCreated(EmailMessage m, G.Message created)
    {
        m.Id = new ItemId(ToEws(created.Id!), created.ChangeKey);
        m.IsNewObject = false;
        if (created.Attachments is { Count: > 0 } atts) m.LoadAttachments(MapAttachments(m, atts));
        else if (m.AttachmentsUnchecked.Count > 0)
        {
            // Graph does not echo attachments on create; list them so the objects get ids, like EWS does
            var rest = created.Id!;
            var listed = Run(() => User.Messages[rest].Attachments.GetAsync(rc => rc.QueryParameters.Select = new[] { "id", "name", "contentType", "size", "isInline", "lastModifiedDateTime" }));
            m.LoadAttachments(MapAttachments(m, listed?.Value ?? new()));
        }
        m.ClearDirty();
    }

    public void Send(EmailMessage m, FolderId? saveCopyIn, bool saveCopy)
    {
        if (saveCopy && saveCopyIn is not null && saveCopyIn.FolderName != WellKnownFolderName.SentItems)
            throw new GraphUnsupportedException("SendAndSaveCopy:CustomFolder", "Graph saves sent copies in Sent Items only; move the copy afterwards.");
        if (m.IsNewObject)
        {
            var big = m.AttachmentsUnchecked.Unsaved.Any(a => (a.Content?.Length ?? 0) > 3 * 1024 * 1024);
            if (big) throw new GraphUnsupportedException("Attachment>3MB", "Graph needs an upload session for attachments over 3 MB; not mapped yet.");
            var body = new SendMailPostRequestBody { Message = Mapping.ToGraph(m, includeAttachments: true), SaveToSentItems = saveCopy };
            Run(() => User.SendMail.PostAsync(body));
            return;
        }
        if (m.DirtyProperties.Count > 0) UpdateItem(m, ConflictResolutionMode.AutoResolve);
        var rest = ToRest(m.Id.UniqueId);
        if (!saveCopy)
        {
            // Graph's /send always files a copy in Sent Items; EWS Send() on a saved draft does not. Re-send the
            // draft's content through sendMail(saveToSentItems=false), then remove the draft (as EWS does).
            var draft = Run(() => User.Messages[rest].GetAsync(rc =>
            {
                rc.QueryParameters.Select = new[] { "subject", "body", "toRecipients", "ccRecipients", "bccRecipients", "importance", "categories", "replyTo" };
                rc.QueryParameters.Expand = new[] { "attachments" };
            }))!;
            var outgoing = new G.Message
            {
                Subject = draft.Subject, Body = draft.Body, ToRecipients = draft.ToRecipients, CcRecipients = draft.CcRecipients,
                BccRecipients = draft.BccRecipients, Importance = draft.Importance, Categories = draft.Categories, ReplyTo = draft.ReplyTo,
                Attachments = (draft.Attachments ?? new()).Select(a => a is G.FileAttachment f
                    ? (G.Attachment)new G.FileAttachment { OdataType = "#microsoft.graph.fileAttachment", Name = f.Name, ContentType = f.ContentType, ContentBytes = f.ContentBytes, IsInline = f.IsInline, ContentId = f.ContentId }
                    : throw new GraphUnsupportedException("Send:DraftWithItemAttachment", "Only file attachments can be re-sent without a Sent Items copy.")).ToList(),
            };
            outgoing.Attachments.AddRange(m.AttachmentsUnchecked.Unsaved.Select(a => (G.Attachment)Mapping.FileAttachment(a)));
            Run(() => User.SendMail.PostAsync(new SendMailPostRequestBody { Message = outgoing, SaveToSentItems = false }));
            Run(() => User.Messages[rest].PermanentDelete.PostAsync());
            return;
        }
        foreach (var a in m.AttachmentsUnchecked.Unsaved.ToList())
            Run(() => User.Messages[rest].Attachments.PostAsync(Mapping.FileAttachment(a)));
        Run(() => User.Messages[rest].Send.PostAsync());
    }

    // ---------- update / move / delete ----------
    public void UpdateItem(Item item, ConflictResolutionMode mode)
    {
        if (item is not EmailMessage m) throw new GraphUnsupportedException("Update:" + item.GetType().Name, "Only EmailMessage updates are mapped.");
        if (mode == ConflictResolutionMode.NeverOverwrite)
            throw new GraphUnsupportedException("ConflictResolutionMode.NeverOverwrite", "Graph PATCH has no change-key precondition on messages; use AutoResolve or AlwaysOverwrite knowingly.");
        var patch = new G.Message();
        var any = false;
        foreach (var p in m.DirtyProperties)
        {
            any = true;
            if (p == EmailMessageSchema.IsRead) patch.IsRead = m.IsRead;
            else if (p == ItemSchema.Subject) patch.Subject = m.Subject;
            else if (p == ItemSchema.Importance) patch.Importance = Mapping.ToGraph(m.Importance);
            else if (p == ItemSchema.Categories) patch.Categories = m.Categories.ToList();
            else if (p == ItemSchema.Body) patch.Body = new G.ItemBody { ContentType = m.Body.BodyType == BodyType.Text ? G.BodyType.Text : G.BodyType.Html, Content = m.Body.Text };
            else throw new GraphUnsupportedException("Update:" + p.Name, "Updating this property is not mapped.");
        }
        if (m.Categories.IsDirty && !m.DirtyProperties.Contains(ItemSchema.Categories)) { patch.Categories = m.Categories.ToList(); any = true; }
        if (!any) return;
        var rest = ToRest(m.Id.UniqueId);
        var updated = Run(() => User.Messages[rest].PatchAsync(patch))!;
        m.Id = new ItemId(m.Id.UniqueId, updated.ChangeKey);
        m.ClearDirty();
    }

    public Item MoveItem(ItemId id, FolderId dest)
    {
        var rest = ToRest(id.UniqueId);
        var body = new MovePostRequestBody { DestinationId = FolderSegment(dest) };
        var moved = Run(() => User.Messages[rest].Move.PostAsync(body))!;
        var m = EmailMessage.Existing(_service);
        m.Id = new ItemId(ToEws(moved.Id!), moved.ChangeKey);
        return m; // like EWS MoveItem: only the new id is loaded
    }

    public void DeleteItem(ItemId id, DeleteMode mode)
    {
        var rest = ToRest(id.UniqueId);
        switch (mode)
        {
            case DeleteMode.MoveToDeletedItems:
                Run(() => User.Messages[rest].Move.PostAsync(new MovePostRequestBody { DestinationId = "deleteditems" }));
                break;
            case DeleteMode.SoftDelete: // recoverable, like EWS SoftDelete
                Run(() => User.Messages[rest].DeleteAsync());
                break;
            case DeleteMode.HardDelete:
                Run(() => User.Messages[rest].PermanentDelete.PostAsync());
                break;
        }
    }

    // ---------- attachments ----------
    public void LoadAttachment(FileAttachment a)
    {
        var itemRest = ToRest(a.Owner.Id.UniqueId);
        var attRest = ToRest(a.Id!);
        var g = Run(() => User.Messages[itemRest].Attachments[attRest].GetAsync());
        if (g is G.FileAttachment f) { a.Content = f.ContentBytes; a.ContentType = f.ContentType; }
        else throw new GraphUnsupportedException("Attachment:" + g?.OdataType, "Only file attachments are mapped.");
    }
}

internal static class AttachmentExtensions
{
    public static FileAttachment WithSize(this FileAttachment a, int size) { a.SetSize(size); return a; }
}
