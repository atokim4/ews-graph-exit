using System.Globalization;
using System.Xml.Linq;
using EwsGraph.Mailbox;

namespace EwsGraph.Stubs.Ews;

/// <summary>Serialises mailbox objects as EWS types elements (element order follows the EWS schema sequences).</summary>
internal static class EwsWriter
{
    private static XNamespace T => Ns.T;

    public static string Utc(DateTimeOffset d) => d.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);

    public static XElement ItemIdEl(MailItem i) =>
        new(T + "ItemId", new XAttribute("Id", Ids.EwsItemId(i.Key)), new XAttribute("ChangeKey", Ids.ChangeKey(i.Key, i.Version)));

    public static XElement FolderIdEl(MailFolder f) =>
        new(T + "FolderId", new XAttribute("Id", Ids.EwsFolderId(f.Key)), new XAttribute("ChangeKey", Ids.ChangeKey(f.Key, f.Version)));

    private static XElement MailboxEl(MailAddress a) =>
        new(T + "Mailbox", new XElement(T + "Name", a.Name), new XElement(T + "EmailAddress", a.Address),
            new XElement(T + "RoutingType", "SMTP"), new XElement(T + "MailboxType", "OneOff"));

    private static XElement Recipients(string name, IEnumerable<MailAddress> list) => new(T + name, list.Select(MailboxEl));

    /// <param name="forFind">FindItem/SyncFolderItems: like Exchange, never return recipient lists (only GetItem does).</param>
    public static XElement Item(Mailbox.Mailbox mb, MailItem i, Shape shape, bool includeBody, bool includeAttachments, bool forFind = false)
    {
        var isEvent = i.Kind == ItemKind.Event;
        var el = new XElement(T + (isEvent ? "CalendarItem" : "Message"), ItemIdEl(i));
        if (shape.IdOnly && shape.Additional.Count == 0) return el;

        var folder = mb.Read(m => m.RequireFolder(i.FolderKey));
        void Add(string fieldUri, Func<object?> value)
        {
            if (!shape.Wants(fieldUri)) return;
            var v = value();
            if (v is not null) el.Add(v);
        }

        Add("item:ParentFolderId", () => new XElement(T + "ParentFolderId", new XAttribute("Id", Ids.EwsFolderId(folder.Key)), new XAttribute("ChangeKey", Ids.ChangeKey(folder.Key, folder.Version))));
        Add("item:ItemClass", () => new XElement(T + "ItemClass", isEvent ? "IPM.Appointment" : "IPM.Note"));
        Add("item:Subject", () => new XElement(T + "Subject", i.Subject));
        Add("item:Sensitivity", () => new XElement(T + "Sensitivity", "Normal"));
        if (includeBody || shape.Additional.Contains("item:Body"))
        {
            var wantText = shape.BodyType == "Text" || (shape.BodyType is null or "Best" && !i.BodyIsHtml);
            var content = wantText ? (i.BodyIsHtml ? Query.HtmlToText(i.Body) : i.Body) : (i.BodyIsHtml ? i.Body : Query.TextToHtml(i.Body));
            el.Add(new XElement(T + "Body", new XAttribute("BodyType", wantText ? "Text" : "HTML"), content));
        }
        if (includeAttachments && i.Attachments.Count > 0 && (!shape.IdOnly || shape.Additional.Contains("item:Attachments")))
            el.Add(new XElement(T + "Attachments", i.Attachments.Select(a => AttachmentEl(i, a, withContent: false))));
        Add("item:DateTimeReceived", () => new XElement(T + "DateTimeReceived", Utc(i.Received)));
        Add("item:Size", () => new XElement(T + "Size", i.Size));
        Add("item:Categories", () => i.Categories.Count == 0 ? null : new XElement(T + "Categories", i.Categories.Select(c => new XElement(T + "String", c))));
        Add("item:Importance", () => new XElement(T + "Importance", i.Importance));
        Add("item:IsSubmitted", () => new XElement(T + "IsSubmitted", "false"));
        Add("item:IsDraft", () => new XElement(T + "IsDraft", i.IsDraft ? "true" : "false"));
        if (!isEvent) Add("item:DateTimeSent", () => i.Sent == default ? null : new XElement(T + "DateTimeSent", Utc(i.Sent)));
        Add("item:DateTimeCreated", () => new XElement(T + "DateTimeCreated", Utc(i.Created)));
        Add("item:HasAttachments", () => new XElement(T + "HasAttachments", i.Attachments.Any(a => !a.IsInline) ? "true" : "false"));

        if (!isEvent)
        {
            Add("message:Sender", () => i.From is null ? null : new XElement(T + "Sender", MailboxEl(i.From)));
            Add("message:ToRecipients", () => forFind || i.To.Count == 0 ? null : Recipients("ToRecipients", i.To));
            Add("message:CcRecipients", () => forFind || i.Cc.Count == 0 ? null : Recipients("CcRecipients", i.Cc));
            Add("message:From", () => i.From is null ? null : new XElement(T + "From", MailboxEl(i.From)));
            Add("message:InternetMessageId", () => new XElement(T + "InternetMessageId", i.InternetMessageId));
            Add("message:IsRead", () => new XElement(T + "IsRead", i.IsRead ? "true" : "false"));
        }
        else
        {
            Add("calendar:Start", () => new XElement(T + "Start", Utc(i.Start)));
            Add("calendar:End", () => new XElement(T + "End", Utc(i.End)));
            Add("calendar:IsAllDayEvent", () => new XElement(T + "IsAllDayEvent", i.IsAllDay ? "true" : "false"));
            Add("calendar:LegacyFreeBusyStatus", () => new XElement(T + "LegacyFreeBusyStatus", "Busy"));
            Add("calendar:Location", () => new XElement(T + "Location", i.Location));
            Add("calendar:CalendarItemType", () => new XElement(T + "CalendarItemType", "Single"));
            Add("calendar:Organizer", () => i.Organizer is null ? null : new XElement(T + "Organizer", MailboxEl(i.Organizer)));
        }
        return el;
    }

    public static XElement AttachmentEl(MailItem i, MailAttachment a, bool withContent)
    {
        var el = new XElement(T + "FileAttachment",
            new XElement(T + "AttachmentId", new XAttribute("Id", Ids.EwsAttachmentId(i.Key, a.Key))),
            new XElement(T + "Name", a.Name),
            new XElement(T + "ContentType", a.ContentType));
        if (a.ContentId is not null) el.Add(new XElement(T + "ContentId", a.ContentId));
        el.Add(new XElement(T + "Size", a.Content.Length),
               new XElement(T + "LastModifiedTime", a.LastModified.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture)),
               new XElement(T + "IsInline", a.IsInline ? "true" : "false"),
               new XElement(T + "IsContactPhoto", "false"));
        if (withContent) el.Add(new XElement(T + "Content", Convert.ToBase64String(a.Content)));
        return el;
    }

    public static XElement Folder(Mailbox.Mailbox mb, MailFolder f, Shape shape) => mb.Read(m =>
    {
        var isCal = f.FolderClass == "IPF.Appointment";
        var el = new XElement(T + (isCal ? "CalendarFolder" : "Folder"), FolderIdEl(f));
        if (shape.IdOnly && shape.Additional.Count == 0) return el;
        var parent = f.ParentKey is int p ? m.RequireFolder(p) : null;
        if (parent is not null && shape.Wants("folder:ParentFolderId"))
            el.Add(new XElement(T + "ParentFolderId", new XAttribute("Id", Ids.EwsFolderId(parent.Key)), new XAttribute("ChangeKey", Ids.ChangeKey(parent.Key, parent.Version))));
        if (shape.Wants("folder:FolderClass")) el.Add(new XElement(T + "FolderClass", f.FolderClass));
        if (shape.Wants("folder:DisplayName")) el.Add(new XElement(T + "DisplayName", f.DisplayName));
        if (shape.Wants("folder:TotalCount")) el.Add(new XElement(T + "TotalCount", m.TotalCount(f.Key)));
        if (shape.Wants("folder:ChildFolderCount")) el.Add(new XElement(T + "ChildFolderCount", m.ChildFolders(f.Key, false).Count));
        if (!isCal && shape.Wants("folder:UnreadCount")) el.Add(new XElement(T + "UnreadCount", m.UnreadCount(f.Key)));
        return el;
    });
}
