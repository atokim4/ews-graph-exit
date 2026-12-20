using System.Globalization;
using System.Xml.Linq;
using EwsGraph.Mailbox;

namespace EwsGraph.Stubs.Ews;

/// <summary>A single m:*ResponseMessage: either content elements (success) or an error code.</summary>
internal sealed record ResponseMessage(IReadOnlyList<object> Content, string? ErrorCode = null, string? ErrorText = null, IReadOnlyList<XAttribute>? Attributes = null)
{
    public static ResponseMessage Ok(params object[] content) => new(content);
}

internal sealed class EwsOperations(Mailbox.Mailbox mb)
{
    private XNamespace M => Ns.M;
    private XNamespace T => Ns.T;

    public IReadOnlyList<ResponseMessage> Dispatch(XElement req) => req.Name.LocalName switch
    {
        "GetFolder" => GetFolder(req),
        "FindFolder" => FindFolder(req),
        "FindItem" => FindItem(req),
        "GetItem" => GetItem(req),
        "CreateItem" => CreateItem(req),
        "SendItem" => SendItem(req),
        "UpdateItem" => UpdateItem(req),
        "DeleteItem" => DeleteItem(req),
        "MoveItem" => MoveItem(req),
        "CreateAttachment" => CreateAttachment(req),
        "GetAttachment" => GetAttachment(req),
        "SyncFolderItems" => SyncFolderItems(req),
        _ => throw new EwsFault("ErrorInvalidRequest", $"Operation {req.Name.LocalName} is not implemented by the stub."),
    };

    private static IReadOnlyList<ResponseMessage> PerElement(IEnumerable<XElement> ids, Func<XElement, ResponseMessage> f) =>
        ids.Select(id =>
        {
            try { return f(id); }
            catch (MailboxException e) { return new ResponseMessage(Array.Empty<object>(), e.Code, e.Message); }
            catch (EwsFault e) { return new ResponseMessage(Array.Empty<object>(), e.Code, e.Message); }
        }).ToList();

    private IReadOnlyList<ResponseMessage> GetFolder(XElement req)
    {
        var shape = EwsReader.ReadShape(req.Element(M + "FolderShape"));
        return PerElement(req.Element(M + "FolderIds")!.Elements(), e =>
        {
            var f = mb.Read(m => m.RequireFolder(EwsReader.FolderKey(mb, e)));
            return ResponseMessage.Ok(new XElement(M + "Folders", EwsWriter.Folder(mb, f, shape)));
        });
    }

    private IReadOnlyList<ResponseMessage> FindFolder(XElement req)
    {
        var shape = EwsReader.ReadShape(req.Element(M + "FolderShape"));
        var deep = (string?)req.Attribute("Traversal") == "Deep";
        var view = req.Element(M + "IndexedPageFolderView");
        var max = view is null ? int.MaxValue : int.Parse((string)view.Attribute("MaxEntriesReturned")!, CultureInfo.InvariantCulture);
        var offset = view is null ? 0 : int.Parse((string?)view.Attribute("Offset") ?? "0", CultureInfo.InvariantCulture);
        string? nameEq = null;
        if (req.Element(M + "Restriction")?.Elements().Single() is { } r)
        {
            var uri = (string?)r.Element(T + "FieldURI")?.Attribute("FieldURI");
            if (r.Name.LocalName != "IsEqualTo" || uri != "folder:DisplayName")
                throw new EwsFault("ErrorUnsupportedQueryFilter", "The stub supports only IsEqualTo(folder:DisplayName) for folder restrictions.");
            nameEq = (string)r.Element(T + "FieldURIOrConstant")!.Element(T + "Constant")!.Attribute("Value")!;
        }
        return PerElement(req.Element(M + "ParentFolderIds")!.Elements(), e =>
        {
            var parent = EwsReader.FolderKey(mb, e);
            var all = mb.ChildFolders(parent, deep)
                .Where(f => nameEq is null || string.Equals(f.DisplayName, nameEq, StringComparison.OrdinalIgnoreCase)).ToList();
            var page = all.Skip(offset).Take(max).ToList();
            var last = offset + page.Count >= all.Count;
            var root = new XElement(M + "RootFolder",
                new XAttribute("TotalItemsInView", all.Count), new XAttribute("IncludesLastItemInRange", last ? "true" : "false"));
            if (!last) root.Add(new XAttribute("IndexedPagingOffset", offset + page.Count));
            root.Add(new XElement(T + "Folders", page.Select(f => EwsWriter.Folder(mb, f, shape))));
            return ResponseMessage.Ok(root);
        });
    }

    private IReadOnlyList<ResponseMessage> FindItem(XElement req)
    {
        var traversal = (string?)req.Attribute("Traversal") ?? "Shallow";
        if (traversal != "Shallow") throw new EwsFault("ErrorInvalidRequest", $"Traversal {traversal} is not supported by the stub.");
        var shape = EwsReader.ReadShape(req.Element(M + "ItemShape"));
        var filter = EwsReader.ReadRestriction(req.Element(M + "Restriction"));
        var sort = EwsReader.ReadSort(req.Element(M + "SortOrder"));
        var paged = req.Element(M + "IndexedPageItemView");
        var cal = req.Element(M + "CalendarView");
        if (req.Element(M + "GroupBy") is not null || req.Element(M + "DistinguishedGroupBy") is not null || req.Element(M + "QueryString") is not null)
            throw new EwsFault("ErrorInvalidRequest", "GroupBy and QueryString (AQS) are not supported by the stub.");

        return PerElement(req.Element(M + "ParentFolderIds")!.Elements(), e =>
        {
            var folder = EwsReader.FolderKey(mb, e);
            var items = mb.ItemsIn(folder);
            XElement root;
            if (cal is not null)
            {
                var start = EwsReader.Date((string)cal.Attribute("StartDate")!);
                var end = EwsReader.Date((string)cal.Attribute("EndDate")!);
                var max = (string?)cal.Attribute("MaxEntriesReturned") is { } mx ? int.Parse(mx, CultureInfo.InvariantCulture) : int.MaxValue;
                var hits = items.Where(i => i.Kind == ItemKind.Event && i.Start < end && i.End > start)
                    .OrderBy(i => i.Start).ThenBy(i => i.Key).ToList();
                if (hits.Count > max)
                    throw new EwsFault("ErrorCalendarViewRangeTooBig", "The calendar view range has more items than MaxEntriesReturned allows.");
                root = new XElement(M + "RootFolder", new XAttribute("TotalItemsInView", hits.Count), new XAttribute("IncludesLastItemInRange", "true"),
                    new XElement(T + "Items", hits.Select(i => EwsWriter.Item(mb, i, shape, false, false, forFind: true))));
            }
            else
            {
                var max = paged is null ? int.MaxValue : int.Parse((string)paged.Attribute("MaxEntriesReturned")!, CultureInfo.InvariantCulture);
                var offset = paged is null ? 0 : int.Parse((string?)paged.Attribute("Offset") ?? "0", CultureInfo.InvariantCulture);
                if ((string?)paged?.Attribute("BasePoint") == "End") throw new EwsFault("ErrorInvalidRequest", "BasePoint=End is not supported by the stub.");
                var all = mb.Read(_ => Query.Apply(items, filter, sort).ToList());
                var page = all.Skip(offset).Take(max).ToList();
                var last = offset + page.Count >= all.Count;
                root = new XElement(M + "RootFolder", new XAttribute("IndexedPagingOffset", offset + page.Count),
                    new XAttribute("TotalItemsInView", all.Count), new XAttribute("IncludesLastItemInRange", last ? "true" : "false"),
                    new XElement(T + "Items", page.Select(i => EwsWriter.Item(mb, i, shape, false, false, forFind: true))));
            }
            return ResponseMessage.Ok(root);
        });
    }

    private IReadOnlyList<ResponseMessage> GetItem(XElement req)
    {
        var shape = EwsReader.ReadShape(req.Element(M + "ItemShape"));
        return PerElement(req.Element(M + "ItemIds")!.Elements(), e =>
        {
            var item = mb.Read(m => m.RequireItem(EwsReader.ItemKey(e)));
            return ResponseMessage.Ok(new XElement(M + "Items", EwsWriter.Item(mb, item, shape, includeBody: !shape.IdOnly, includeAttachments: true)));
        });
    }

    private IReadOnlyList<ResponseMessage> CreateItem(XElement req)
    {
        var disposition = (string?)req.Attribute("MessageDisposition") ?? "SaveOnly";
        var savedFolder = req.Element(M + "SavedItemFolderId")?.Elements().Single() is { } sf ? EwsReader.FolderKey(mb, sf) : (int?)null;
        return PerElement(req.Element(M + "Items")!.Elements(), e =>
        {
            if (e.Name.LocalName != "Message") throw new EwsFault("ErrorInvalidRequest", $"CreateItem for {e.Name.LocalName} is not supported by the stub.");
            var drafts = mb.Read(m => m.RequireWellKnown(WellKnown.Drafts).Key);
            var now = mb.Tick();
            var item = mb.AddItem(ItemKind.Message, drafts, i =>
            {
                i.Subject = (string?)e.Element(T + "Subject") ?? "";
                var body = e.Element(T + "Body");
                i.Body = (string?)body ?? "";
                i.BodyIsHtml = (string?)body?.Attribute("BodyType") != "Text";
                i.To = EwsReader.Mailboxes(e.Element(T + "ToRecipients"));
                i.Cc = EwsReader.Mailboxes(e.Element(T + "CcRecipients"));
                i.Bcc = EwsReader.Mailboxes(e.Element(T + "BccRecipients"));
                i.Importance = (string?)e.Element(T + "Importance") ?? "Normal";
                i.Categories = e.Element(T + "Categories")?.Elements(T + "String").Select(s => (string)s).ToList() ?? new();
                i.IsDraft = true; i.IsRead = true; i.Created = now; i.Received = now;
                i.From = mb.Owner;
            });
            foreach (var fa in e.Element(T + "Attachments")?.Elements(T + "FileAttachment") ?? Enumerable.Empty<XElement>())
                mb.AddAttachment(item.Key, (string)fa.Element(T + "Name")!, (string?)fa.Element(T + "ContentType") ?? "application/octet-stream",
                    Convert.FromBase64String((string)fa.Element(T + "Content")!), (bool?)fa.Element(T + "IsInline") ?? false);
            switch (disposition)
            {
                case "SaveOnly":
                    if (savedFolder is int f && f != drafts) mb.Move(item.Key, f);
                    var saved = mb.Read(m => m.RequireItem(item.Key));
                    var created = new XElement(T + "Message", EwsWriter.ItemIdEl(saved));
                    // EWS echoes ids of attachments created inline so the client marks them as saved
                    if (saved.Attachments.Count > 0)
                        created.Add(new XElement(T + "Attachments", saved.Attachments.Select(a => new XElement(T + "FileAttachment",
                            new XElement(T + "AttachmentId", new XAttribute("Id", Ids.EwsAttachmentId(saved.Key, a.Key)),
                                new XAttribute("RootItemId", Ids.EwsItemId(saved.Key)), new XAttribute("RootItemChangeKey", Ids.ChangeKey(saved.Key, saved.Version)))))));
                    return ResponseMessage.Ok(new XElement(M + "Items", created));
                case "SendOnly":
                    mb.Send(item.Key, saveCopy: false);
                    return ResponseMessage.Ok(new XElement(M + "Items"));
                case "SendAndSaveCopy":
                    var sent = mb.Send(item.Key, saveCopy: true)!;
                    if (savedFolder is int sf2 && sf2 != sent.FolderKey) mb.Move(sent.Key, sf2);
                    return ResponseMessage.Ok(new XElement(M + "Items"));
                default:
                    throw new EwsFault("ErrorInvalidRequest", $"MessageDisposition {disposition} is invalid.");
            }
        });
    }

    private IReadOnlyList<ResponseMessage> SendItem(XElement req)
    {
        var save = (string?)req.Attribute("SaveItemToFolder") != "false";
        var savedFolder = req.Element(M + "SavedItemFolderId")?.Elements().Single() is { } sf ? EwsReader.FolderKey(mb, sf) : (int?)null;
        return PerElement(req.Element(M + "ItemIds")!.Elements(), e =>
        {
            var sent = mb.Send(EwsReader.ItemKey(e), save);
            if (sent is not null && savedFolder is int f && f != sent.FolderKey) mb.Move(sent.Key, f);
            return ResponseMessage.Ok();
        });
    }

    private IReadOnlyList<ResponseMessage> UpdateItem(XElement req)
    {
        return PerElement(req.Element(M + "ItemChanges")!.Elements(T + "ItemChange"), change =>
        {
            var key = EwsReader.ItemKey(change.Element(T + "ItemId")!);
            foreach (var u in change.Element(T + "Updates")!.Elements())
            {
                var uri = (string?)u.Element(T + "FieldURI")?.Attribute("FieldURI");
                var payload = u.Elements().Skip(1).FirstOrDefault();
                switch (u.Name.LocalName, uri)
                {
                    case ("SetItemField", "message:IsRead"):
                        mb.SetRead(key, bool.Parse((string)payload!.Element(T + "IsRead")!));
                        break;
                    case ("SetItemField", "item:Subject"):
                        mb.Update(key, i => i.Subject = (string)payload!.Element(T + "Subject")!);
                        break;
                    case ("SetItemField", "item:Categories"):
                        mb.Update(key, i => i.Categories = payload!.Element(T + "Categories")!.Elements(T + "String").Select(s => (string)s).ToList());
                        break;
                    case ("SetItemField", "item:Importance"):
                        mb.Update(key, i => i.Importance = (string)payload!.Element(T + "Importance")!);
                        break;
                    default:
                        throw new EwsFault("ErrorInvalidPropertyUpdateSentMessage", $"The stub cannot apply {u.Name.LocalName} on {uri ?? "(non-FieldURI path)"}.");
                }
            }
            var item = mb.Read(m => m.RequireItem(key));
            return new ResponseMessage(new object[]
            {
                new XElement(M + "Items", new XElement(T + (item.Kind == ItemKind.Event ? "CalendarItem" : "Message"), EwsWriter.ItemIdEl(item))),
                new XElement(M + "ConflictResults", new XElement(T + "Count", 0)),
            });
        });
    }

    private IReadOnlyList<ResponseMessage> DeleteItem(XElement req)
    {
        var mode = (string?)req.Attribute("DeleteType") ?? "MoveToDeletedItems";
        return PerElement(req.Element(M + "ItemIds")!.Elements(), e =>
        {
            var key = EwsReader.ItemKey(e);
            mb.Read(m => m.RequireItem(key));
            if (mode == "MoveToDeletedItems") mb.Move(key, mb.Read(m => m.RequireWellKnown(WellKnown.DeletedItems).Key));
            else mb.Remove(key);
            return ResponseMessage.Ok();
        });
    }

    private IReadOnlyList<ResponseMessage> MoveItem(XElement req)
    {
        var to = EwsReader.FolderKey(mb, req.Element(M + "ToFolderId")!.Elements().Single());
        return PerElement(req.Element(M + "ItemIds")!.Elements(), e =>
        {
            var moved = mb.Move(EwsReader.ItemKey(e), to);
            return ResponseMessage.Ok(new XElement(M + "Items", new XElement(T + "Message", EwsWriter.ItemIdEl(moved))));
        });
    }

    private IReadOnlyList<ResponseMessage> CreateAttachment(XElement req)
    {
        var parent = EwsReader.ItemKey(req.Element(M + "ParentItemId")!);
        return PerElement(req.Element(M + "Attachments")!.Elements(), fa =>
        {
            if (fa.Name.LocalName != "FileAttachment") throw new EwsFault("ErrorInvalidRequest", "Only FileAttachment is supported by the stub.");
            var a = mb.AddAttachment(parent, (string)fa.Element(T + "Name")!, (string?)fa.Element(T + "ContentType") ?? "application/octet-stream",
                Convert.FromBase64String((string)fa.Element(T + "Content")!), (bool?)fa.Element(T + "IsInline") ?? false, (string?)fa.Element(T + "ContentId"));
            var item = mb.Read(m => m.RequireItem(parent));
            return ResponseMessage.Ok(new XElement(M + "Attachments", new XElement(T + "FileAttachment",
                new XElement(T + "AttachmentId", new XAttribute("Id", Ids.EwsAttachmentId(parent, a.Key)),
                    new XAttribute("RootItemId", Ids.EwsItemId(parent)), new XAttribute("RootItemChangeKey", Ids.ChangeKey(parent, item.Version))))));
        });
    }

    private IReadOnlyList<ResponseMessage> GetAttachment(XElement req)
    {
        return PerElement(req.Element(M + "AttachmentIds")!.Elements(), e =>
        {
            if (!Ids.TryAttachmentKey((string)e.Attribute("Id")!, out var itemKey, out var attKey))
                throw new EwsFault("ErrorInvalidIdMalformed", "Id is malformed.");
            var item = mb.Read(m => m.RequireItem(itemKey));
            var a = item.Attachments.FirstOrDefault(x => x.Key == attKey)
                ?? throw new EwsFault("ErrorAttachmentNotFound", "The attachment could not be found.");
            return ResponseMessage.Ok(new XElement(M + "Attachments", EwsWriter.AttachmentEl(item, a, withContent: true)));
        });
    }

    private IReadOnlyList<ResponseMessage> SyncFolderItems(XElement req)
    {
        var shape = EwsReader.ReadShape(req.Element(M + "ItemShape"));
        var folder = EwsReader.FolderKey(mb, req.Element(M + "SyncFolderId")!.Elements().Single());
        var max = int.Parse((string)req.Element(M + "MaxChangesReturned")!, CultureInfo.InvariantCulture);
        var cursor = SyncCursor.Decode((string?)req.Element(M + "SyncState"), "ews");
        try
        {
            var page = SyncEngine.Page(mb, folder, cursor, max);
            var changes = new XElement(M + "Changes");
            foreach (var c in page.Entries)
            {
                switch (c.Kind)
                {
                    case ChangeKind.Create: changes.Add(new XElement(T + "Create", EwsWriter.Item(mb, c.Item!, shape, false, false, forFind: true))); break;
                    case ChangeKind.Update: changes.Add(new XElement(T + "Update", EwsWriter.Item(mb, c.Item!, shape, false, false, forFind: true))); break;
                    case ChangeKind.ReadFlag:
                        changes.Add(new XElement(T + "ReadFlagChange", EwsWriter.ItemIdEl(c.Item!), new XElement(T + "IsRead", c.Item!.IsRead ? "true" : "false")));
                        break;
                    case ChangeKind.Delete:
                        changes.Add(new XElement(T + "Delete", new XElement(T + "ItemId", new XAttribute("Id", Ids.EwsItemId(c.ItemKey)))));
                        break;
                }
            }
            return new[] { ResponseMessage.Ok(new XElement(M + "SyncState", page.Next.Encode("ews")),
                new XElement(M + "IncludesLastItemInRange", page.IncludesLast ? "true" : "false"), changes) };
        }
        catch (MailboxException e) { return new[] { new ResponseMessage(Array.Empty<object>(), e.Code, e.Message) }; }
    }
}
