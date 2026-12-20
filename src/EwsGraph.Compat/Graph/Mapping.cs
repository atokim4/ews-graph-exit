using System.Globalization;
using Microsoft.Exchange.WebServices.Data;
using G = Microsoft.Graph.Models;

namespace EwsGraph.Compat.Graph;

/// <summary>Graph models -> EWS property bags and back. Only properties present in the Graph payload are marked loaded.</summary>
internal static class Mapping
{
    internal const string SizeProp = "Integer 0x0E08";       // PidTagMessageSize
    internal const string ClassProp = "String 0x001A";       // PidTagMessageClass
    internal const string NativeBodyProp = "Integer 0x1016"; // PidTagNativeBody: 1 = plain text, 3 = HTML

    /// <summary>$select for a message: FindItem-like (no body/recipients) or GetItem-like.</summary>
    public static (string[] Select, string[] Expand, bool TextBody) MessageQuery(PropertySet set, bool forBind)
    {
        var sel = new List<string> { "id", "changeKey" };
        var expand = new List<string>();
        var ext = new List<string>();
        if (set.BasePropertySet == BasePropertySet.FirstClassProperties)
        {
            sel.AddRange(new[] { "subject", "receivedDateTime", "sentDateTime", "createdDateTime", "importance", "hasAttachments",
                "categories", "parentFolderId", "isDraft", "isRead", "from", "sender", "internetMessageId" });
            if (forBind)
            {
                sel.AddRange(new[] { "body", "toRecipients", "ccRecipients", "bccRecipients" });
                expand.Add("attachments($select=id,name,contentType,size,isInline,lastModifiedDateTime)");
                ext.Add(SizeProp); ext.Add(ClassProp);
                if (set.RequestedBodyType is null or BodyType.Best) ext.Add(NativeBodyProp);
            }
        }
        foreach (var p in set.OfType<PropertyDefinition>())
        {
            if (p == ItemSchema.Size) { ext.Add(SizeProp); continue; }
            if (p == ItemSchema.ItemClass) { ext.Add(ClassProp); continue; }
            if (p == ItemSchema.Attachments) { expand.Add("attachments($select=id,name,contentType,size,isInline,lastModifiedDateTime)"); continue; }
            if (p.GraphSelect is null) throw new GraphUnsupportedException("PropertySet:" + p.Name, "No Graph equivalent is mapped for this property.");
            sel.Add(p.GraphSelect);
        }
        ext = ext.Distinct().ToList();
        if (ext.Count > 0)
            expand.Add("singleValueExtendedProperties($filter=" + string.Join(" or ", ext.Select(e => $"id eq '{e}'")) + ")");
        return (sel.Distinct().ToArray(), expand.Distinct().ToArray(), set.RequestedBodyType == BodyType.Text);
    }

    /// <summary>Compares "Integer 0x0E08" with "Integer 0xe08" (Graph may normalise the hex tag).</summary>
    internal static bool SameTag(string? a, string b)
    {
        static (string, int)? Parse(string? s)
        {
            var parts = s?.Split(' ', 2);
            if (parts is not { Length: 2 } || !parts[1].StartsWith("0x", StringComparison.OrdinalIgnoreCase)) return null;
            return int.TryParse(parts[1][2..], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var tag) ? (parts[0].ToLowerInvariant(), tag) : null;
        }
        return Parse(a) is { } x && Parse(b) is { } y && x == y;
    }

    public static DateTime ToService(DateTimeOffset? d, TimeZoneInfo zone)
    {
        if (d is null) return default;
        var utc = d.Value.UtcDateTime;
        if (zone == TimeZoneInfo.Utc || zone.Id == "UTC" || zone.Id == "Etc/UTC") return DateTime.SpecifyKind(utc, DateTimeKind.Utc);
        if (zone == TimeZoneInfo.Local) return utc.ToLocalTime();
        return DateTime.SpecifyKind(TimeZoneInfo.ConvertTimeFromUtc(utc, zone), DateTimeKind.Unspecified);
    }

    /// <summary>
    /// EWS delivers bodies inside XML, and XML parsers turn CRLF and lone CR into LF. Code written against EWS
    /// therefore never saw '\r'; Graph JSON keeps it. Normalise so string comparisons and splits behave the same.
    /// </summary>
    public static string XmlNewlines(string s) => s.Contains('\r') ? s.Replace("\r\n", "\n").Replace('\r', '\n') : s;

    /// <summary>PidTagNativeBody from the expanded extended properties (null if absent).</summary>
    public static int? NativeBody(G.Message g) =>
        g.SingleValueExtendedProperties?.FirstOrDefault(x => SameTag(x.Id, NativeBodyProp)) is { Value: { } v }
            ? int.Parse(v, CultureInfo.InvariantCulture) : null;

    public static EmailAddress? Address(G.Recipient? r) =>
        r?.EmailAddress is { } a ? new EmailAddress(a.Name ?? "", a.Address ?? "") : null;

    public static Importance Importance(G.Importance? i) => i switch
    {
        G.Importance.Low => Microsoft.Exchange.WebServices.Data.Importance.Low,
        G.Importance.High => Microsoft.Exchange.WebServices.Data.Importance.High,
        _ => Microsoft.Exchange.WebServices.Data.Importance.Normal,
    };

    public static G.Importance ToGraph(Importance i) => i switch
    {
        Microsoft.Exchange.WebServices.Data.Importance.Low => G.Importance.Low,
        Microsoft.Exchange.WebServices.Data.Importance.High => G.Importance.High,
        _ => G.Importance.Normal,
    };

    /// <summary>Copies a Graph message into an EWS message object. <paramref name="ewsId"/> is the translated id.</summary>
    public static void Fill(EmailMessage m, G.Message g, string ewsId, IReadOnlySet<string> selected, TimeZoneInfo zone, Func<string, string> folderToEws)
    {
        m.Id = new ItemId(ewsId, g.ChangeKey);
        void If(string name, PropertyDefinition p, Func<object?> value) { if (selected.Contains(name)) m.SetLoaded(p, value()); }
        If("subject", ItemSchema.Subject, () => g.Subject ?? "");
        If("receivedDateTime", ItemSchema.DateTimeReceived, () => ToService(g.ReceivedDateTime, zone));
        If("sentDateTime", ItemSchema.DateTimeSent, () => ToService(g.SentDateTime, zone));
        If("createdDateTime", ItemSchema.DateTimeCreated, () => ToService(g.CreatedDateTime, zone));
        If("importance", ItemSchema.Importance, () => Importance(g.Importance));
        If("hasAttachments", ItemSchema.HasAttachments, () => g.HasAttachments ?? false);
        If("categories", ItemSchema.Categories, () => new StringList(g.Categories ?? new List<string>()));
        If("parentFolderId", ItemSchema.ParentFolderId, () => g.ParentFolderId is null ? null : new FolderId(folderToEws(g.ParentFolderId), null));
        If("isDraft", ItemSchema.IsDraft, () => g.IsDraft ?? false);
        If("isRead", EmailMessageSchema.IsRead, () => g.IsRead ?? false);
        If("from", EmailMessageSchema.From, () => Address(g.From));
        If("sender", EmailMessageSchema.Sender, () => Address(g.Sender));
        If("internetMessageId", EmailMessageSchema.InternetMessageId, () => g.InternetMessageId);
        If("body", ItemSchema.Body, () => g.Body is null ? null
            : new MessageBody(g.Body.ContentType == G.BodyType.Text ? BodyType.Text : BodyType.HTML, XmlNewlines(g.Body.Content ?? "")));
        If("toRecipients", EmailMessageSchema.ToRecipients, () => new EmailAddressCollection((g.ToRecipients ?? new()).Select(Address)!));
        If("ccRecipients", EmailMessageSchema.CcRecipients, () => new EmailAddressCollection((g.CcRecipients ?? new()).Select(Address)!));
        If("bccRecipients", EmailMessageSchema.BccRecipients, () => new EmailAddressCollection((g.BccRecipients ?? new()).Select(Address)!));
        foreach (var x in g.SingleValueExtendedProperties ?? new())
        {
            if (SameTag(x.Id, SizeProp)) m.SetLoaded(ItemSchema.Size, int.Parse(x.Value!, CultureInfo.InvariantCulture));
            if (SameTag(x.Id, ClassProp)) m.SetLoaded(ItemSchema.ItemClass, x.Value);
        }
    }

    public static G.Message ToGraph(EmailMessage m, bool includeAttachments)
    {
        var g = new G.Message
        {
            Subject = m.TryGetProperty<string>(ItemSchema.Subject, out var s) ? s : null,
            ToRecipients = Recipients(m.ToRecipients),
            CcRecipients = Recipients(m.CcRecipients),
            BccRecipients = Recipients(m.BccRecipients),
        };
        if (m.TryGetProperty<MessageBody>(ItemSchema.Body, out var b) && b is not null)
            g.Body = new G.ItemBody { ContentType = b.BodyType == BodyType.Text ? G.BodyType.Text : G.BodyType.Html, Content = b.Text ?? "" };
        if (m.DirtyProperties.Contains(ItemSchema.Importance)) g.Importance = ToGraph(m.Importance);
        if (m.DirtyProperties.Contains(ItemSchema.Categories) || (m.TryGetProperty<StringList>(ItemSchema.Categories, out var c) && c!.Count > 0))
            g.Categories = m.Categories.ToList();
        if (m.DirtyProperties.Contains(EmailMessageSchema.From)) g.From = Recipient(m.From);
        if (includeAttachments && m.AttachmentsUnchecked.Unsaved.Any())
            g.Attachments = m.AttachmentsUnchecked.Unsaved.Select(a => (G.Attachment)FileAttachment(a)).ToList();
        return g;
    }

    public static G.FileAttachment FileAttachment(FileAttachment a) => new()
    {
        OdataType = "#microsoft.graph.fileAttachment",
        Name = a.Name, ContentBytes = a.Content, IsInline = a.IsInline, ContentId = a.ContentId,
        ContentType = a.ContentType ?? Mime(a.Name),
    };

    /// <summary>EWS infers the MIME type from the file name when none is given; do the same.</summary>
    private static string Mime(string? name) => Path.GetExtension(name ?? "").ToLowerInvariant() switch
    {
        ".txt" => "text/plain", ".csv" => "text/csv", ".htm" or ".html" => "text/html", ".pdf" => "application/pdf",
        ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg", ".gif" => "image/gif", ".json" => "application/json",
        ".xml" => "text/xml", ".zip" => "application/zip", ".docx" => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        ".xlsx" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        _ => "application/octet-stream",
    };

    private static List<G.Recipient> Recipients(EmailAddressCollection list) => list.Select(Recipient).ToList();
    private static G.Recipient Recipient(EmailAddress a) => new() { EmailAddress = new G.EmailAddress { Name = a.Name, Address = a.Address } };
}
