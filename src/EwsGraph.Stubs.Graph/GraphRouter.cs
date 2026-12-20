using System.Globalization;
using System.Text.Json.Nodes;
using EwsGraph.Mailbox;
using Microsoft.AspNetCore.Http;

namespace EwsGraph.Stubs.Graph;

internal sealed class GraphRouter(Mailbox.Mailbox mb, HttpContext ctx, Uri baseUrl)
{
    private const int DefaultPage = 10;
    public const string UserId = "5f1c2e1a-0000-4000-8000-00000000b0b0";
    private string M => ctx.Request.Method;
    private IQueryCollection Q => ctx.Request.Query;

    public Result Route(string[] s, JsonObject? body)
    {
        // Action parameters are PascalCase in Graph's CSDL (InputIds, Message, DestinationId) and the SDK sends
        // them that way, while the docs show camelCase: accept both, as Graph does.
        if (body is not null && s.Length > 0 && s[^1] is "translateExchangeIds" or "sendMail" or "move" or "copy")
            body = Camel(body);
        int i;
        if (s is ["me"] && M == "GET")
            return new(200, new JsonObject { ["id"] = UserId, ["userPrincipalName"] = mb.Owner.Address, ["mail"] = mb.Owner.Address, ["displayName"] = mb.Owner.Name });
        if (s.Length >= 1 && s[0] == "me") i = 1;
        else if (s.Length >= 2 && s[0] == "users")
        {
            if (!string.Equals(s[1], mb.Owner.Address, StringComparison.OrdinalIgnoreCase) && s[1] != UserId)
                throw new GraphError(404, "ErrorInvalidUser", $"The requested user '{s[1]}' is invalid.");
            i = 2;
        }
        else throw new GraphError(400, "BadRequest", "Resource not found for the segment '" + (s.FirstOrDefault() ?? "") + "'.");
        // the SDK calls functions with parentheses (delta()); Graph accepts both forms
        var r = s[i..].Select(x => x.EndsWith("()", StringComparison.Ordinal) ? x[..^2] : x).ToArray();
        var root = $"{baseUrl}/{string.Join('/', s[..i])}";

        return (M, r) switch
        {
            ("POST", ["translateExchangeIds"]) => Translate(body!),
            ("POST", ["sendMail"]) => SendMail(body!),
            ("GET", ["mailFolders"]) => ListFolders(mb.Read(m => m.RequireWellKnown(WellKnown.MsgFolderRoot).Key), root + "/mailFolders"),
            ("GET", ["mailFolders", var f]) => new(200, GraphJson.Folder(mb, mb.Read(m => m.RequireFolder(MailFolderKey(f))))),
            ("GET", ["mailFolders", var f, "childFolders"]) => ListFolders(MailFolderKey(f), $"{root}/mailFolders/{f}/childFolders"),
            ("GET", ["mailFolders", var f, "messages"]) => ListMessages(MailFolderKey(f), $"{root}/mailFolders/{f}/messages"),
            ("POST", ["mailFolders", var f, "messages"]) => CreateDraft(body!, MailFolderKey(f)),
            ("GET", ["mailFolders", var f, "messages", "delta"]) => Delta(MailFolderKey(f), $"{root}/mailFolders/{f}/messages/delta"),
            ("POST", ["messages"]) => CreateDraft(body!, mb.Read(m => m.RequireWellKnown(WellKnown.Drafts).Key)),
            ("GET", ["messages", var id]) => GetMessage(id),
            ("PATCH", ["messages", var id]) => Patch(id, body!),
            ("DELETE", ["messages", var id]) => Delete(id),
            ("POST", ["messages", var id, "send"]) => Send(id),
            ("POST", ["messages", var id, "move"]) => Move(id, body!),
            ("POST", ["messages", var id, "permanentDelete"]) => Delete(id),
            ("GET", ["messages", var id, "attachments"]) => ListAttachments(id),
            ("POST", ["messages", var id, "attachments"]) => AddAttachment(id, body!),
            ("GET", ["messages", var id, "attachments", var aid]) => GetAttachment(id, aid),
            ("GET", ["events", var eid]) => GetEvent(eid),
            ("GET", ["calendar"]) => new(200, GraphJson.Calendar(mb.Read(m => m.RequireWellKnown(WellKnown.Calendar)), mb.Owner)),
            ("GET", ["calendars"]) => new(200, new JsonObject { ["value"] = new JsonArray(mb.Read(m => m.ChildFolders(m.RequireWellKnown(WellKnown.MsgFolderRoot).Key, true))
                .Where(f => f.FolderClass == "IPF.Appointment").Select(f => (JsonNode)GraphJson.Calendar(f, mb.Owner)).ToArray()) }),
            ("GET", ["calendarView"]) => CalendarView(mb.Read(m => m.RequireWellKnown(WellKnown.Calendar).Key), root + "/calendarView"),
            ("GET", ["calendar", "calendarView"]) => CalendarView(mb.Read(m => m.RequireWellKnown(WellKnown.Calendar).Key), root + "/calendar/calendarView"),
            ("GET", ["calendars", var c, "calendarView"]) => CalendarView(CalendarKey(c), $"{root}/calendars/{c}/calendarView"),
            _ => throw new GraphError(400, "BadRequest", $"Unsupported request: {M} /{string.Join('/', r)} (not part of the stub)."),
        };
    }

    private static JsonObject Camel(JsonObject o)
    {
        var r = new JsonObject();
        foreach (var (k, v) in o.ToList()) { o.Remove(k); r[char.ToLowerInvariant(k[0]) + k[1..]] = v; }
        return r;
    }

    // ---------- ids ----------
    private static int ItemKey(string restId)
    {
        if (restId.IndexOfAny(new[] { '/', '+' }) >= 0 || !Ids.TryItemKey(Ids.ToEws(restId), out var key))
            throw new GraphError(400, "ErrorInvalidIdMalformed", "Id is malformed.");
        return key;
    }

    private int MailFolderKey(string idOrName)
    {
        var wk = idOrName.ToLowerInvariant() switch
        {
            "inbox" => WellKnown.Inbox, "sentitems" => WellKnown.SentItems, "drafts" => WellKnown.Drafts,
            "deleteditems" => WellKnown.DeletedItems, "msgfolderroot" => WellKnown.MsgFolderRoot, _ => WellKnown.None,
        };
        if (wk != WellKnown.None) return mb.Read(m => m.RequireWellKnown(wk).Key);
        if (idOrName.IndexOfAny(new[] { '/', '+' }) >= 0 || !Ids.TryFolderKey(Ids.ToEws(idOrName), out var key))
            throw new GraphError(400, "ErrorInvalidIdMalformed", "Id is malformed.");
        var f = mb.Read(m => m.RequireFolder(key));
        if (f.FolderClass == "IPF.Appointment") throw new GraphError(404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return key;
    }

    private int CalendarKey(string id)
    {
        if (!Ids.TryFolderKey(Ids.ToEws(id), out var key) || mb.Read(m => m.RequireFolder(key)).FolderClass != "IPF.Appointment")
            throw new GraphError(404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return key;
    }

    // ---------- query options ----------
    private int Top(int max = 1000)
    {
        if (!Q.TryGetValue("$top", out var t)) return DefaultPage;
        if (!int.TryParse(t, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) || n < 1 || n > max)
            throw new GraphError(400, "ErrorInvalidUrlQuery", $"$top must be between 1 and {max}.");
        return n;
    }

    private int Skip() => Q.TryGetValue("$skip", out var s) ? int.Parse(s!, CultureInfo.InvariantCulture) : 0;

    private IReadOnlySet<string>? Select() =>
        Q.TryGetValue("$select", out var s) ? s.ToString().Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).ToHashSet() : null;

    private bool WantText() =>
        ctx.Request.Headers["Prefer"].Any(p => p!.Contains("outlook.body-content-type=\"text\"", StringComparison.OrdinalIgnoreCase)
                                             || p!.Contains("outlook.body-content-type=text", StringComparison.OrdinalIgnoreCase));

    private string NextLink(string self, int skip)
    {
        var parts = Q.Where(kv => kv.Key != "$skip").Select(kv => $"{kv.Key}={Uri.EscapeDataString(kv.Value!)}").Append($"$skip={skip}");
        return $"{self}?{string.Join('&', parts)}";
    }

    // ---------- folders ----------
    private Result ListFolders(int parent, string self)
    {
        var all = mb.ChildFolders(parent, false).Where(f => f.FolderClass != "IPF.Appointment").ToList();
        if (Q.TryGetValue("$filter", out var filter))
        {
            var m = System.Text.RegularExpressions.Regex.Match(filter!, @"^\s*displayName\s+eq\s+'((?:[^']|'')*)'\s*$");
            if (!m.Success) throw new GraphError(400, "ErrorInvalidUrlQueryFilter", "The stub supports only displayName eq '...' on mailFolders.");
            var name = m.Groups[1].Value.Replace("''", "'");
            all = all.Where(f => string.Equals(f.DisplayName, name, StringComparison.OrdinalIgnoreCase)).ToList();
        }
        var top = Top(); var skip = Skip();
        var page = all.Skip(skip).Take(top).ToList();
        var o = new JsonObject { ["value"] = new JsonArray(page.Select(f => (JsonNode)GraphJson.Folder(mb, f)).ToArray()) };
        if (Q.ContainsKey("$count")) o["@odata.count"] = all.Count;
        if (skip + page.Count < all.Count) o["@odata.nextLink"] = NextLink(self, skip + page.Count);
        return new(200, o);
    }

    // ---------- messages ----------
    private Result ListMessages(int folder, string self)
    {
        Mailbox.Filter? filter = null;
        IReadOnlyList<Prop> filterProps = Array.Empty<Prop>();
        if (Q.TryGetValue("$filter", out var f)) (filter, filterProps) = ODataFilter.Parse(f!);
        var sort = new List<Sort>();
        if (Q.TryGetValue("$orderby", out var ob))
        {
            foreach (var part in ob.ToString().Split(',', StringSplitOptions.TrimEntries))
            {
                var bits = part.Split(' ', StringSplitOptions.RemoveEmptyEntries);
                if (!ODataFilter.TryProp(bits[0], out var p)) throw new GraphError(400, "BadRequest", $"Could not find a property named '{bits[0]}'.");
                sort.Add(new Sort(p, bits.Length > 1 && bits[1].Equals("desc", StringComparison.OrdinalIgnoreCase)));
            }
            // documented rule for messages: $orderby properties must lead the $filter, in the same order
            if (filter is not null)
            {
                var ok = sort.Count <= filterProps.Count && sort.Select((s, k) => filterProps[k] == s.Prop).All(x => x);
                if (!ok) throw new GraphError(400, "InefficientFilter", "The restriction or sort order is too complex for this operation.");
            }
        }
        if (Q.ContainsKey("$search")) throw new GraphError(400, "BadRequest", "$search is not supported by the stub.");
        var items = mb.ItemsIn(folder).Where(i => i.Kind == ItemKind.Message);
        var all = mb.Read(_ => Query.Apply(items, filter, sort).ToList());
        var top = Top(); var skip = Skip();
        var page = all.Skip(skip).Take(top).ToList();
        var sel = Select(); var text = WantText();
        if (text) ctx.Response.Headers["Preference-Applied"] = "outlook.body-content-type=\"text\"";
        var o = new JsonObject { ["value"] = new JsonArray(mb.Read(_ => page.Select(i => (JsonNode)Expand(i, GraphJson.Message(i, sel, text))).ToArray())) };
        if (string.Equals(Q["$count"], "true", StringComparison.OrdinalIgnoreCase)) o["@odata.count"] = all.Count;
        if (skip + page.Count < all.Count) o["@odata.nextLink"] = NextLink(self, skip + page.Count);
        return new(200, o);
    }

    private Result GetMessage(string id)
    {
        var item = mb.Read(m => m.RequireItem(ItemKey(id)));
        var text = WantText();
        if (text) ctx.Response.Headers["Preference-Applied"] = "outlook.body-content-type=\"text\"";
        var sel = Select();
        if (item.Kind == ItemKind.Event) throw new GraphError(404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return new(200, mb.Read(_ => Expand(item, GraphJson.Message(item, sel, text))));
    }

    /// <summary>
    /// $expand subset: attachments (metadata, no content) and singleValueExtendedProperties filtered by id. Graph
    /// returns extended property ids with the hex tag normalised (e.g. "Integer 0xe08"), which the stub mimics.
    /// </summary>
    private JsonObject Expand(MailItem i, JsonObject o)
    {
        if (!Q.TryGetValue("$expand", out var ex)) return o;
        foreach (var part in SplitTopLevel(ex.ToString()))
        {
            if (part.StartsWith("attachments", StringComparison.Ordinal))
                o["attachments"] = new JsonArray(i.Attachments.Select(a => (JsonNode)GraphJson.Attachment(i, a, withContent: !part.Contains("$select") || part.Contains("contentBytes"))).ToArray());
            else if (part.StartsWith("singleValueExtendedProperties", StringComparison.Ordinal))
            {
                var wanted = System.Text.RegularExpressions.Regex.Matches(part, @"id eq '(\w+) 0x([0-9A-Fa-f]+)'")
                    .Select(m => (Type: m.Groups[1].Value, Tag: Convert.ToInt32(m.Groups[2].Value, 16))).ToList();
                var arr = new JsonArray();
                foreach (var (type, tag) in wanted)
                {
                    string? value = (type, tag) switch
                    {
                        ("Integer", 0x0E08) => i.Size.ToString(CultureInfo.InvariantCulture),
                        ("String", 0x001A) => i.Kind == ItemKind.Event ? "IPM.Appointment" : "IPM.Note",
                        ("Integer", 0x1016) => i.BodyIsHtml ? "3" : "1", // PidTagNativeBody: 1 plain text, 3 HTML
                        _ => null,
                    };
                    if (value is not null) arr.Add(new JsonObject { ["id"] = $"{type} 0x{tag:x}", ["value"] = value });
                }
                o["singleValueExtendedProperties"] = arr;
            }
            else throw new GraphError(400, "BadRequest", $"$expand '{part}' is not supported by the stub.");
        }
        return o;
    }

    private static IEnumerable<string> SplitTopLevel(string s)
    {
        var depth = 0; var start = 0;
        for (var k = 0; k < s.Length; k++)
        {
            if (s[k] == '(') depth++;
            else if (s[k] == ')') depth--;
            else if (s[k] == ',' && depth == 0) { yield return s[start..k].Trim(); start = k + 1; }
        }
        yield return s[start..].Trim();
    }

    private static List<MailAddress> Recipients(JsonNode? arr) =>
        arr?.AsArray().Select(r => new MailAddress(
            (string?)r!["emailAddress"]!["name"] ?? (string)r["emailAddress"]!["address"]!,
            (string?)r["emailAddress"]!["address"] ?? throw new GraphError(400, "ErrorInvalidRecipients", "Recipient address is missing."))).ToList()
        ?? new List<MailAddress>();

    private MailItem CreateFrom(JsonObject msg, int folder)
    {
        var now = mb.Tick();
        var item = mb.AddItem(ItemKind.Message, folder, i =>
        {
            i.Subject = (string?)msg["subject"] ?? "";
            i.Body = (string?)msg["body"]?["content"] ?? "";
            i.BodyIsHtml = !string.Equals((string?)msg["body"]?["contentType"], "text", StringComparison.OrdinalIgnoreCase);
            i.To = Recipients(msg["toRecipients"]); i.Cc = Recipients(msg["ccRecipients"]); i.Bcc = Recipients(msg["bccRecipients"]);
            var imp = (string?)msg["importance"] ?? "normal";
            i.Importance = char.ToUpperInvariant(imp[0]) + imp[1..].ToLowerInvariant();
            i.Categories = msg["categories"]?.AsArray().Select(c => (string)c!).ToList() ?? new();
            i.IsDraft = true; i.IsRead = true; i.Created = now; i.Received = now; i.From = mb.Owner;
        });
        foreach (var a in msg["attachments"]?.AsArray() ?? new JsonArray()) AddAttachmentTo(item.Key, a!.AsObject());
        return item;
    }

    private MailAttachment AddAttachmentTo(int key, JsonObject a)
    {
        if ((string?)a["@odata.type"] is not "#microsoft.graph.fileAttachment" and not "microsoft.graph.fileAttachment")
            throw new GraphError(400, "BadRequest", "Only fileAttachment is supported by the stub.");
        var bytes = Convert.FromBase64String((string?)a["contentBytes"] ?? throw new GraphError(400, "BadRequest", "contentBytes is required."));
        if (bytes.Length > 3 * 1024 * 1024)
            throw new GraphError(413, "ErrorAttachmentSizeShouldNotBeLessThanMinimumSize", "Attachments over 3 MB need an upload session.");
        return mb.AddAttachment(key, (string)a["name"]!, (string?)a["contentType"] ?? "application/octet-stream", bytes,
            (bool?)a["isInline"] ?? false, (string?)a["contentId"]);
    }

    private Result SendMail(JsonObject body)
    {
        var msg = body["message"]?.AsObject() ?? throw new GraphError(400, "ErrorInvalidRequest", "message is required.");
        var save = (bool?)body["saveToSentItems"] ?? true;
        var draft = CreateFrom(msg, mb.Read(m => m.RequireWellKnown(WellKnown.Drafts).Key));
        mb.Send(draft.Key, save);
        return new(202, null);
    }

    private Result CreateDraft(JsonObject body, int folder)
    {
        var item = CreateFrom(body, folder);
        return new(201, mb.Read(_ => GraphJson.Message(item, null, false)));
    }

    private Result Send(string id) { mb.Send(ItemKey(id), saveCopy: true); return new(202, null); }

    private Result Patch(string id, JsonObject body)
    {
        var key = ItemKey(id);
        foreach (var (name, value) in body)
        {
            if (name.StartsWith("@odata.", StringComparison.Ordinal)) continue;
            switch (name)
            {
                case "isRead": mb.SetRead(key, (bool)value!); break;
                case "subject": mb.Update(key, i => i.Subject = (string)value!); break;
                case "importance": mb.Update(key, i => { var v = (string)value!; i.Importance = char.ToUpperInvariant(v[0]) + v[1..]; }); break;
                case "categories": mb.Update(key, i => i.Categories = value!.AsArray().Select(c => (string)c!).ToList()); break;
                case "singleValueExtendedProperties":
                    foreach (var p in value!.AsArray())
                    {
                        // only PidTagDeleteAfterSubmit is writable in the stub; Graph may normalise the tag's hex case
                        var pid = ((string?)p!["id"] ?? "").Split(' ');
                        if (pid.Length != 2 || !pid[0].Equals("Boolean", StringComparison.OrdinalIgnoreCase) || Convert.ToInt32(pid[1], 16) != 0x0E01)
                            throw new GraphError(400, "ErrorInvalidPropertyUpdate", $"The stub cannot set extended property '{(string?)p["id"]}'.");
                        var on = bool.Parse((string)p["value"]!);
                        mb.Update(key, i => i.DeleteAfterSubmit = on);
                    }
                    break;
                default: throw new GraphError(400, "ErrorInvalidPropertyUpdate", $"The stub cannot update '{name}'.");
            }
        }
        return new(200, mb.Read(m => GraphJson.Message(m.RequireItem(key), null, false)));
    }

    private Result Delete(string id) { mb.Remove(ItemKey(id)); return new(204, null); }

    private Result Move(string id, JsonObject body)
    {
        var dest = MailFolderKey((string?)body["destinationId"] ?? throw new GraphError(400, "ErrorInvalidRequest", "destinationId is required."));
        var moved = mb.Move(ItemKey(id), dest);
        return new(201, mb.Read(_ => GraphJson.Message(moved, null, false)));
    }

    // ---------- attachments ----------
    private Result ListAttachments(string id)
    {
        var item = mb.Read(m => m.RequireItem(ItemKey(id)));
        var sel = Select();
        return new(200, new JsonObject
        {
            ["value"] = new JsonArray(item.Attachments.Select(a => (JsonNode)GraphJson.Attachment(item, a, withContent: sel is null || sel.Contains("contentBytes"))).ToArray()),
        });
    }

    private Result GetAttachment(string id, string aid)
    {
        var item = mb.Read(m => m.RequireItem(ItemKey(id)));
        if (!Ids.TryAttachmentKey(Ids.ToEws(aid), out var ik, out var ak) || ik != item.Key)
            throw new GraphError(400, "ErrorInvalidIdMalformed", "Id is malformed.");
        var a = item.Attachments.FirstOrDefault(x => x.Key == ak) ?? throw new GraphError(404, "ErrorItemNotFound", "The attachment was not found.");
        return new(200, GraphJson.Attachment(item, a, withContent: true));
    }

    private Result AddAttachment(string id, JsonObject body)
    {
        var key = ItemKey(id);
        var a = AddAttachmentTo(key, body);
        var item = mb.Read(m => m.RequireItem(key));
        return new(201, GraphJson.Attachment(item, a, withContent: false));
    }

    // ---------- calendar ----------
    private Result GetEvent(string id)
    {
        var item = mb.Read(m => m.RequireItem(ItemKey(id)));
        if (item.Kind != ItemKind.Event) throw new GraphError(404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return new(200, mb.Read(_ => GraphJson.Event(item, Select())));
    }

    private Result CalendarView(int calendar, string self)
    {
        if (!Q.TryGetValue("startDateTime", out var sv) || !Q.TryGetValue("endDateTime", out var ev))
            throw new GraphError(400, "ErrorInvalidParameter", "This request requires a time window specified by the query string parameters StartDateTime and EndDateTime.");
        var start = DateTimeOffset.Parse(sv!, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal);
        var end = DateTimeOffset.Parse(ev!, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal);
        var hits = mb.ItemsIn(calendar).Where(i => i.Kind == ItemKind.Event && i.Start < end && i.End > start);
        // Graph documents no default order for calendarView; the stub uses storage order unless $orderby asks
        hits = Q.TryGetValue("$orderby", out var ob) && ob.ToString().StartsWith("start/dateTime", StringComparison.Ordinal)
            ? hits.OrderBy(i => i.Start).ThenBy(i => i.Key) : hits.OrderBy(i => i.Key);
        var all = hits.ToList();
        var top = Top(); var skip = Skip();
        var page = all.Skip(skip).Take(top).ToList();
        var sel = Select();
        var o = new JsonObject { ["value"] = new JsonArray(mb.Read(_ => page.Select(i => (JsonNode)GraphJson.Event(i, sel)).ToArray())) };
        if (skip + page.Count < all.Count) o["@odata.nextLink"] = NextLink(self, skip + page.Count);
        return new(200, o);
    }

    // ---------- delta ----------
    private Result Delta(int folder, string self)
    {
        var token = (string?)Q["$deltatoken"] ?? (string?)Q["$skiptoken"];
        var cursor = SyncCursor.Decode(token, "graph");
        var max = DefaultPage;
        foreach (var p in ctx.Request.Headers["Prefer"])
        {
            var m = System.Text.RegularExpressions.Regex.Match(p!, @"odata\.maxpagesize=(\d+)");
            if (m.Success) max = Math.Clamp(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), 1, 512);
        }
        var page = SyncEngine.Page(mb, folder, cursor, max);
        var sel = Select();
        var value = new JsonArray();
        mb.Read(_ =>
        {
            foreach (var e in page.Entries)
            {
                if (e.Kind == ChangeKind.Delete)
                    value.Add(new JsonObject { ["@odata.type"] = "#microsoft.graph.message", ["id"] = Ids.RestItemId(e.ItemKey), ["@removed"] = new JsonObject { ["reason"] = "deleted" } });
                else if (e.Item!.Kind == ItemKind.Message)
                    value.Add(GraphJson.Message(e.Item, sel, false)); // Graph delta does not say whether it was a create, an update or a read flip
            }
            return 0;
        });
        var o = new JsonObject { ["value"] = value };
        var next = page.Next.Encode("graph");
        var selQ = sel is null ? "" : "&$select=" + Uri.EscapeDataString(string.Join(',', sel));
        if (page.IncludesLast) o["@odata.deltaLink"] = $"{self}?$deltatoken={Uri.EscapeDataString(next)}{selQ}";
        else o["@odata.nextLink"] = $"{self}?$skiptoken={Uri.EscapeDataString(next)}{selQ}";
        return new(200, o);
    }

    // ---------- translateExchangeIds ----------
    private Result Translate(JsonObject body)
    {
        var src = (string?)body["sourceIdType"] ?? throw new GraphError(400, "ErrorInvalidRequest", "sourceIdType is required.");
        var dst = (string?)body["targetIdType"] ?? throw new GraphError(400, "ErrorInvalidRequest", "targetIdType is required.");
        var ids = body["inputIds"]?.AsArray().Select(x => (string)x!).ToList() ?? throw new GraphError(400, "ErrorInvalidRequest", "inputIds is required.");
        if (ids.Count > 1000) throw new GraphError(400, "ErrorInvalidRequest", "inputIds supports at most 1000 ids.");
        string[] supported = { "ewsId", "restId" };
        if (!supported.Contains(src) || !supported.Contains(dst))
            throw new GraphError(400, "ErrorInvalidRequest", "The stub translates only between ewsId and restId.");
        var value = new JsonArray();
        foreach (var id in ids)
        {
            var asEws = src == "ewsId" ? id : Ids.ToEws(id);
            var valid = Ids.TryItemKey(asEws, out _) || Ids.TryFolderKey(asEws, out _) || Ids.TryAttachmentKey(asEws, out _, out _);
            if (!valid) throw new GraphError(400, "ErrorInvalidIdMalformed", $"Id is malformed.");
            value.Add(new JsonObject { ["sourceId"] = id, ["targetId"] = dst == "ewsId" ? asEws : Ids.ToRest(asEws) });
        }
        return new(200, new JsonObject { ["value"] = value });
    }
}
