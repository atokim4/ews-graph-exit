using Microsoft.Exchange.WebServices.Data;

namespace Parity.Scenarios;

/// <summary>
/// Call-site programs written against the EWS Managed API surface, the way production code calls it. This exact
/// file is compiled twice: once against Microsoft.Exchange.WebServices 2.2.0 (baseline, talking SOAP to the EWS
/// stub) and once against EwsGraph.Compat (talking REST to the Graph stub). Nothing in here may be shim-aware.
/// </summary>
internal static class Scenarios
{
    public static readonly string[] Names =
    {
        "find_inbox_paged", "find_unread_sorted", "find_and_filter", "find_or_not_filter", "bind_body_text",
        "download_attachments", "send_html", "send_with_attachment", "save_draft_then_send", "mark_read_and_move",
        "find_folders_deep", "find_folder_by_name", "calendar_view", "sync_folder_items", "bind_not_found",
        "delete_to_deleted_items", "contains_case_sensitive",
    };

    public static void Run(string name, ExchangeService s, Transcript t)
    {
        switch (name)
        {
            case "find_inbox_paged": FindInboxPaged(s, t); break;
            case "find_unread_sorted": FindUnreadSorted(s, t); break;
            case "find_and_filter": FindAndFilter(s, t); break;
            case "find_or_not_filter": FindOrNotFilter(s, t); break;
            case "bind_body_text": BindBodyText(s, t); break;
            case "download_attachments": DownloadAttachments(s, t); break;
            case "send_html": SendHtml(s, t); break;
            case "send_with_attachment": SendWithAttachment(s, t); break;
            case "save_draft_then_send": SaveDraftThenSend(s, t); break;
            case "mark_read_and_move": MarkReadAndMove(s, t); break;
            case "find_folders_deep": FindFoldersDeep(s, t); break;
            case "find_folder_by_name": FindFolderByName(s, t); break;
            case "calendar_view": CalendarViewScenario(s, t); break;
            case "sync_folder_items": SyncFolderItems(s, t); break;
            case "bind_not_found": BindNotFound(s, t); break;
            case "delete_to_deleted_items": DeleteToDeletedItems(s, t); break;
            case "contains_case_sensitive": ContainsCaseSensitive(s, t); break;
            default: throw new ArgumentException("unknown scenario " + name);
        }
    }

    private static void Row(Transcript t, Item i)
    {
        var m = (EmailMessage)i;
        t.Line("msg", m.Id.UniqueId, m.Subject, m.From?.Address, m.DateTimeReceived, m.IsRead, m.HasAttachments, m.Importance);
    }

    private static void FindInboxPaged(ExchangeService s, Transcript t)
    {
        var view = new ItemView(7);
        FindItemsResults<Item> page;
        do
        {
            page = s.FindItems(WellKnownFolderName.Inbox, view);
            t.Line("page", view.Offset, page.TotalCount, page.MoreAvailable, page.NextPageOffset);
            foreach (var i in page.Items) Row(t, i);
            if (page.NextPageOffset is int next) view.Offset = next;
        } while (page.MoreAvailable);
    }

    private static void FindUnreadSorted(ExchangeService s, Transcript t)
    {
        var view = new ItemView(50);
        view.OrderBy.Add(ItemSchema.DateTimeReceived, SortDirection.Ascending);
        var r = s.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), view);
        t.Line("unread", r.TotalCount);
        foreach (var i in r.Items) Row(t, i);
    }

    private static void FindAndFilter(ExchangeService s, Transcript t)
    {
        var filter = new SearchFilter.SearchFilterCollection(LogicalOperator.And,
            new SearchFilter.ContainsSubstring(ItemSchema.Subject, "status"),
            new SearchFilter.IsGreaterThanOrEqualTo(ItemSchema.DateTimeReceived, new DateTime(2026, 11, 5, 0, 0, 0, DateTimeKind.Utc)),
            new SearchFilter.IsEqualTo(ItemSchema.HasAttachments, true));
        var view = new ItemView(20);
        view.OrderBy.Add(ItemSchema.DateTimeReceived, SortDirection.Descending);
        var r = s.FindItems(WellKnownFolderName.Inbox, filter, view);
        t.Line("and", r.TotalCount);
        foreach (var i in r.Items) Row(t, i);
    }

    private static void FindOrNotFilter(ExchangeService s, Transcript t)
    {
        var filter = new SearchFilter.SearchFilterCollection(LogicalOperator.Or,
            new SearchFilter.IsEqualTo(ItemSchema.Importance, Importance.High),
            new SearchFilter.SearchFilterCollection(LogicalOperator.And,
                new SearchFilter.ContainsSubstring(ItemSchema.Subject, "Lunch", ContainmentMode.Prefixed, ComparisonMode.IgnoreCase),
                new SearchFilter.Not(new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, true))));
        var r = s.FindItems(WellKnownFolderName.Inbox, filter, new ItemView(30));
        t.Line("or", r.TotalCount);
        foreach (var i in r.Items) Row(t, i);
    }

    private static Item FirstInbox(ExchangeService s, int skip = 0)
    {
        var view = new ItemView(1, skip);
        view.OrderBy.Add(ItemSchema.DateTimeReceived, SortDirection.Ascending);
        return s.FindItems(WellKnownFolderName.Inbox, view).Items.Single();
    }

    private static void BindBodyText(ExchangeService s, Transcript t)
    {
        foreach (var skip in new[] { 0, 3 })
        {
            var id = FirstInbox(s, skip).Id;
            var html = EmailMessage.Bind(s, id);
            t.Line("html", html.Subject, html.Body.BodyType, html.Body.Text, html.ToRecipients.Count, html.ToRecipients[0].Address, html.InternetMessageId);
            var text = EmailMessage.Bind(s, id, new PropertySet(BasePropertySet.FirstClassProperties) { RequestedBodyType = BodyType.Text });
            t.Line("text", text.Body.BodyType, text.Body.Text, text.DateTimeSent, text.Size > 0);
        }
    }

    private static void DownloadAttachments(ExchangeService s, Transcript t)
    {
        var r = s.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(ItemSchema.HasAttachments, true), new ItemView(10));
        t.Line("with-attachments", r.TotalCount);
        foreach (var i in r.Items)
        {
            i.Load();
            foreach (var a in i.Attachments)
            {
                if (a is not FileAttachment fa) { t.Line("non-file", a.Name); continue; }
                fa.Load();
                t.Line("file", i.Subject, fa.Name, fa.ContentType, fa.Size, fa.IsInline, fa.Content);
            }
        }
    }

    private static void SentReport(ExchangeService s, Transcript t, string subject)
    {
        var r = s.FindItems(WellKnownFolderName.SentItems, new SearchFilter.IsEqualTo(ItemSchema.Subject, subject), new ItemView(5));
        t.Line("sent-items", r.TotalCount);
        foreach (var i in r.Items)
        {
            var m = EmailMessage.Bind(s, i.Id);
            t.Line("sent", m.Subject, m.Body.BodyType, m.ToRecipients.Count, m.CcRecipients.Count, m.HasAttachments, m.IsDraft, m.DateTimeSent);
            foreach (var a in m.Attachments) t.Line("att", a.Name, a.Size);
        }
    }

    private static void SendHtml(ExchangeService s, Transcript t)
    {
        var m = new EmailMessage(s) { Subject = "Parity send 1", Body = new MessageBody(BodyType.HTML, "<p>Hi <b>there</b></p>") };
        m.ToRecipients.Add("dana@partner.example.org");
        m.CcRecipients.Add(new EmailAddress("Chen Wu", "chen.wu@example.com"));
        m.SendAndSaveCopy();
        SentReport(s, t, "Parity send 1");
    }

    private static void SendWithAttachment(ExchangeService s, Transcript t)
    {
        var m = new EmailMessage(s) { Subject = "Parity send 2", Body = new MessageBody(BodyType.Text, "see attached") };
        m.ToRecipients.Add("ava.stone@example.com");
        m.Attachments.AddFileAttachment("numbers.csv", System.Text.Encoding.UTF8.GetBytes("a,b\n1,2\n"));
        m.SendAndSaveCopy();
        SentReport(s, t, "Parity send 2");
    }

    private static void SaveDraftThenSend(ExchangeService s, Transcript t)
    {
        var m = new EmailMessage(s) { Subject = "Parity draft", Body = new MessageBody("draft body") };
        m.ToRecipients.Add("eli.novak@example.com");
        m.Save(WellKnownFolderName.Drafts);
        var drafts = s.FindItems(WellKnownFolderName.Drafts, new ItemView(10));
        t.Line("drafts", drafts.TotalCount, drafts.Items.Count > 0 ? drafts.Items[0].Subject : null);
        var d = EmailMessage.Bind(s, m.Id);
        t.Line("draft", d.Subject, d.IsDraft);
        d.Send();
        t.Line("drafts-after", s.FindItems(WellKnownFolderName.Drafts, new ItemView(10)).TotalCount);
        SentReport(s, t, "Parity draft");
    }

    private static FolderId FolderByName(ExchangeService s, string name)
    {
        var r = s.FindFolders(WellKnownFolderName.MsgFolderRoot, new SearchFilter.IsEqualTo(FolderSchema.DisplayName, name),
            new FolderView(5) { Traversal = FolderTraversal.Deep });
        return r.Folders.Single().Id;
    }

    private static void MarkReadAndMove(ExchangeService s, Transcript t)
    {
        var unread = s.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), new ItemView(2));
        var first = (EmailMessage)unread.Items[0];
        first.IsRead = true;
        first.Update(ConflictResolutionMode.AutoResolve);
        var reread = EmailMessage.Bind(s, first.Id, new PropertySet(EmailMessageSchema.IsRead, ItemSchema.Subject));
        t.Line("marked", reread.Subject, reread.IsRead);
        var support = FolderByName(s, "Support");
        var moved = unread.Items[1].Move(support);
        t.Line("moved", Item.Bind(s, moved.Id).Subject);
        var inSupport = s.FindItems(support, new ItemView(10));
        t.Line("support", inSupport.TotalCount);
        foreach (var i in inSupport.Items) Row(t, i);
        t.Line("inbox-unread", Folder.Bind(s, WellKnownFolderName.Inbox).UnreadCount);
    }

    private static void FindFoldersDeep(ExchangeService s, Transcript t)
    {
        var r = s.FindFolders(WellKnownFolderName.MsgFolderRoot, new FolderView(50) { Traversal = FolderTraversal.Deep });
        t.Line("folders", r.TotalCount);
        foreach (var f in r.Folders) t.Line("folder", f.DisplayName, f.FolderClass, f.TotalCount, f.ChildFolderCount);
        var inbox = Folder.Bind(s, WellKnownFolderName.Inbox);
        t.Line("inbox", inbox.DisplayName, inbox.TotalCount, inbox.UnreadCount, inbox.ChildFolderCount);
    }

    private static void FindFolderByName(ExchangeService s, Transcript t)
    {
        var id = FolderByName(s, "Invoices");
        var f = Folder.Bind(s, id);
        t.Line("invoices", f.DisplayName, f.TotalCount);
        var view = new ItemView(10);
        view.OrderBy.Add(ItemSchema.DateTimeReceived, SortDirection.Descending);
        foreach (var i in f.FindItems(view).Items) Row(t, i);
        t.Line("children", f.FindFolders(new FolderView(10)).Folders.Select(x => x.DisplayName).FirstOrDefault());
    }

    private static void CalendarViewScenario(ExchangeService s, Transcript t)
    {
        var cal = CalendarFolder.Bind(s, WellKnownFolderName.Calendar, new PropertySet());
        var view = new CalendarView(new DateTime(2026, 12, 15, 0, 0, 0, DateTimeKind.Utc), new DateTime(2026, 12, 20, 0, 0, 0, DateTimeKind.Utc), 20);
        var r = cal.FindAppointments(view);
        t.Line("appointments", r.TotalCount);
        foreach (var a in r.Items) t.Line("appt", a.Subject, a.Start, a.End, a.Location, a.IsAllDayEvent, a.Organizer?.Address);
    }

    private static void SyncFolderItems(ExchangeService s, Transcript t)
    {
        string? state = null;
        var rounds = 0;
        ChangeCollection<ItemChange> changes;
        do
        {
            changes = s.SyncFolderItems(new FolderId(WellKnownFolderName.Inbox), PropertySet.IdOnly, null, 8, SyncFolderItemsScope.NormalItems, state);
            state = changes.SyncState;
            rounds++;
            t.Line("initial-round", rounds, changes.Count, changes.MoreChangesAvailable, changes.Count(c => c.ChangeType == ChangeType.Create));
        } while (changes.MoreChangesAvailable);

        var unread = s.FindItems(WellKnownFolderName.Inbox, new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), new ItemView(2));
        var a = (EmailMessage)unread.Items[0];
        a.IsRead = true; a.Update(ConflictResolutionMode.AutoResolve);
        unread.Items[1].Delete(DeleteMode.HardDelete);

        changes = s.SyncFolderItems(new FolderId(WellKnownFolderName.Inbox), PropertySet.IdOnly, null, 8, SyncFolderItemsScope.NormalItems, state);
        t.Line("delta", changes.Count, changes.MoreChangesAvailable);
        foreach (var c in changes.OrderBy(c => c.ItemId.UniqueId, StringComparer.Ordinal))
            t.Line("change", c.ChangeType, c.ItemId.UniqueId, c.ChangeType == ChangeType.ReadFlagChange ? c.IsRead : null);
        var again = s.SyncFolderItems(new FolderId(WellKnownFolderName.Inbox), PropertySet.IdOnly, null, 8, SyncFolderItemsScope.NormalItems, changes.SyncState);
        t.Line("quiet", again.Count, again.MoreChangesAvailable);
    }

    private static void BindNotFound(ExchangeService s, Transcript t)
    {
        var real = FirstInbox(s).Id;
        try
        {
            EmailMessage.Bind(s, new ItemId("AAMkADEyMzQ1Njc4OWFiY2RlZg=="));
            t.Line("unexpected", "bound");
        }
        catch (ServiceResponseException e) { t.Line("error", e.ErrorCode); }
        var item = Item.Bind(s, real);
        item.Delete(DeleteMode.HardDelete);
        try { Item.Bind(s, real); t.Line("unexpected", "bound deleted"); }
        catch (ServiceResponseException e) { t.Line("error-deleted", e.ErrorCode); }
    }

    private static void DeleteToDeletedItems(ExchangeService s, Transcript t)
    {
        var i = FirstInbox(s, 2);
        i.Delete(DeleteMode.MoveToDeletedItems);
        var del = s.FindItems(WellKnownFolderName.DeletedItems, new ItemView(5));
        t.Line("deleted-items", del.TotalCount, del.Items[0].Subject);
        t.Line("inbox-total", Folder.Bind(s, WellKnownFolderName.Inbox).TotalCount);
    }

    private static void ContainsCaseSensitive(ExchangeService s, Transcript t)
    {
        // Exact (case-sensitive) substring match. Graph's contains() is case-insensitive, so a faithful shim
        // must refuse this instead of returning a superset.
        var r = s.FindItems(WellKnownFolderName.Inbox,
            new SearchFilter.ContainsSubstring(ItemSchema.Subject, "re:", ContainmentMode.Substring, ComparisonMode.Exact), new ItemView(10));
        t.Line("exact", r.TotalCount);
    }
}
