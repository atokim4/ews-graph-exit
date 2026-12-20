using System.Globalization;
using System.Text.Json.Nodes;
using EwsGraph.Mailbox;

namespace EwsGraph.Stubs.Graph;

/// <summary>Serialises mailbox objects in Graph v1.0 resource shapes (message, event, mailFolder, fileAttachment).</summary>
internal static class GraphJson
{
    public static string Utc(DateTimeOffset d) => d.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
    private static string Local(DateTimeOffset d) => d.UtcDateTime.ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff", CultureInfo.InvariantCulture);

    private static JsonObject Addr(MailAddress a) => new() { ["emailAddress"] = new JsonObject { ["name"] = a.Name, ["address"] = a.Address } };
    private static JsonArray Addrs(IEnumerable<MailAddress> list) => new(list.Select(a => (JsonNode)Addr(a)).ToArray());

    private static JsonObject Body(MailItem i, bool wantText)
    {
        var content = wantText ? (i.BodyIsHtml ? Query.HtmlToText(i.Body) : i.Body) : (i.BodyIsHtml ? i.Body : Query.TextToHtml(i.Body));
        return new JsonObject { ["contentType"] = wantText ? "text" : "html", ["content"] = content };
    }

    public static JsonObject Message(MailItem i, IReadOnlySet<string>? select, bool wantText)
    {
        var o = new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.message",
            ["@odata.etag"] = $"W/\"{Ids.ChangeKey(i.Key, i.Version)}\"",
            ["id"] = Ids.RestItemId(i.Key),
        };
        void Add(string name, Func<JsonNode?> value)
        {
            if (select is null || select.Contains(name)) o[name] = value();
        }
        Add("createdDateTime", () => Utc(i.Created));
        Add("lastModifiedDateTime", () => Utc(i.Created));
        Add("changeKey", () => Ids.ChangeKey(i.Key, i.Version));
        Add("categories", () => new JsonArray(i.Categories.Select(c => (JsonNode)JsonValue.Create(c)!).ToArray()));
        Add("receivedDateTime", () => Utc(i.Received));
        Add("sentDateTime", () => i.Sent == default ? null : Utc(i.Sent));
        Add("hasAttachments", () => i.Attachments.Any(a => !a.IsInline));
        Add("internetMessageId", () => i.InternetMessageId);
        Add("subject", () => i.Subject);
        Add("bodyPreview", () => { var t = i.BodyIsHtml ? Query.HtmlToText(i.Body) : i.Body; return t.Length > 255 ? t[..255] : t; });
        Add("importance", () => i.Importance.ToLowerInvariant());
        Add("parentFolderId", () => Ids.RestFolderId(i.FolderKey));
        Add("isRead", () => i.IsRead);
        Add("isDraft", () => i.IsDraft);
        Add("body", () => Body(i, wantText));
        Add("sender", () => i.From is null ? null : Addr(i.From));
        Add("from", () => i.From is null ? null : Addr(i.From));
        Add("toRecipients", () => Addrs(i.To));
        Add("ccRecipients", () => Addrs(i.Cc));
        Add("bccRecipients", () => Addrs(i.Bcc));
        return o;
    }

    public static JsonObject Event(MailItem i, IReadOnlySet<string>? select)
    {
        var o = new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.event",
            ["@odata.etag"] = $"W/\"{Ids.ChangeKey(i.Key, i.Version)}\"",
            ["id"] = Ids.RestItemId(i.Key),
        };
        void Add(string name, Func<JsonNode?> value)
        {
            if (select is null || select.Contains(name)) o[name] = value();
        }
        Add("createdDateTime", () => Utc(i.Created));
        Add("changeKey", () => Ids.ChangeKey(i.Key, i.Version));
        Add("subject", () => i.Subject);
        Add("body", () => Body(i, false));
        Add("start", () => new JsonObject { ["dateTime"] = Local(i.Start), ["timeZone"] = "UTC" });
        Add("end", () => new JsonObject { ["dateTime"] = Local(i.End), ["timeZone"] = "UTC" });
        Add("location", () => new JsonObject { ["displayName"] = i.Location });
        Add("isAllDay", () => i.IsAllDay);
        Add("showAs", () => "busy");
        Add("type", () => "singleInstance");
        Add("organizer", () => i.Organizer is null ? null : Addr(i.Organizer));
        Add("hasAttachments", () => i.Attachments.Any(a => !a.IsInline));
        Add("importance", () => i.Importance.ToLowerInvariant());
        return o;
    }

    public static JsonObject Folder(Mailbox.Mailbox mb, MailFolder f) => mb.Read(m => new JsonObject
    {
        ["id"] = Ids.RestFolderId(f.Key),
        ["displayName"] = f.DisplayName,
        ["parentFolderId"] = f.ParentKey is int p ? Ids.RestFolderId(p) : null,
        ["childFolderCount"] = m.ChildFolders(f.Key, false).Count(c => c.FolderClass != "IPF.Appointment"),
        ["unreadItemCount"] = m.UnreadCount(f.Key),
        ["totalItemCount"] = m.TotalCount(f.Key),
        ["isHidden"] = false,
    });

    public static JsonObject Calendar(MailFolder f, MailAddress owner) => new()
    {
        ["id"] = Ids.RestFolderId(f.Key),
        ["name"] = f.DisplayName,
        ["changeKey"] = Ids.ChangeKey(f.Key, f.Version),
        ["isDefaultCalendar"] = f.WellKnown == WellKnown.Calendar,
        ["canEdit"] = true,
        ["owner"] = new JsonObject { ["name"] = owner.Name, ["address"] = owner.Address },
    };

    public static JsonObject Attachment(MailItem i, MailAttachment a, bool withContent)
    {
        var o = new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.fileAttachment",
            ["id"] = Ids.RestAttachmentId(i.Key, a.Key),
            ["lastModifiedDateTime"] = Utc(a.LastModified),
            ["name"] = a.Name,
            ["contentType"] = a.ContentType,
            ["size"] = a.Content.Length,
            ["isInline"] = a.IsInline,
            ["contentId"] = a.ContentId,
        };
        if (withContent) o["contentBytes"] = Convert.ToBase64String(a.Content);
        return o;
    }
}
