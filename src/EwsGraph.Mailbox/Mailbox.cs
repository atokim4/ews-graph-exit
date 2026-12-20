namespace EwsGraph.Mailbox;

public sealed class MailboxException(string code, string message) : Exception(message)
{
    /// <summary>EWS-style response code, e.g. ErrorItemNotFound. The Graph stub maps it to an HTTP status.</summary>
    public string Code { get; } = code;
}

/// <summary>
/// One in-memory mailbox served by both protocol stubs. Every mutation is appended to a change log so that
/// EWS SyncFolderItems and Graph delta observe the same history. Time comes from a deterministic clock so a
/// scenario run twice (once over EWS, once over Graph) produces identical timestamps.
/// </summary>
public sealed class Mailbox
{
    private readonly object _gate = new();
    private readonly Dictionary<int, MailFolder> _folders = new();
    private readonly Dictionary<int, MailItem> _items = new();
    private readonly List<Change> _log = new();
    private int _nextKey = 1;
    private long _seq;
    private DateTimeOffset _now;

    public Mailbox(string ownerAddress, string ownerName, DateTimeOffset clockStart)
    {
        Owner = new MailAddress(ownerName, ownerAddress);
        _now = clockStart;
    }

    public MailAddress Owner { get; }

    /// <summary>Returns the clock and advances it by one second.</summary>
    public DateTimeOffset Tick() { lock (_gate) { _now = _now.AddSeconds(1); return _now; } }

    public T Read<T>(Func<Mailbox, T> f) { lock (_gate) return f(this); }

    // ---------- folders ----------
    public MailFolder AddFolder(string name, int? parent, WellKnown wk = WellKnown.None, string folderClass = "IPF.Note")
    {
        lock (_gate)
        {
            if (parent is int p) RequireFolder(p);
            var f = new MailFolder { Key = _nextKey++, DisplayName = name, ParentKey = parent, WellKnown = wk, FolderClass = folderClass };
            _folders.Add(f.Key, f);
            return f;
        }
    }

    public MailFolder RequireFolder(int key) =>
        _folders.TryGetValue(key, out var f) ? f : throw new MailboxException("ErrorFolderNotFound", "The specified folder could not be found in the store.");

    public MailFolder RequireWellKnown(WellKnown wk) =>
        _folders.Values.FirstOrDefault(f => f.WellKnown == wk) ?? throw new MailboxException("ErrorFolderNotFound", $"Well-known folder {wk} does not exist.");

    public IReadOnlyList<MailFolder> ChildFolders(int parent, bool deep)
    {
        lock (_gate)
        {
            RequireFolder(parent);
            var direct = _folders.Values.Where(f => f.ParentKey == parent).OrderBy(f => f.Key).ToList();
            if (!deep) return direct;
            var all = new List<MailFolder>();
            foreach (var f in direct) { all.Add(f); all.AddRange(ChildFolders(f.Key, true)); }
            return all;
        }
    }

    public int TotalCount(int folder) { lock (_gate) return _items.Values.Count(i => i.FolderKey == folder); }
    public int UnreadCount(int folder) { lock (_gate) return _items.Values.Count(i => i.FolderKey == folder && !i.IsRead && i.Kind == ItemKind.Message); }

    // ---------- items ----------
    public IReadOnlyList<MailItem> ItemsIn(int folder)
    {
        lock (_gate) { RequireFolder(folder); return _items.Values.Where(i => i.FolderKey == folder).ToList(); }
    }

    public MailItem RequireItem(int key) =>
        _items.TryGetValue(key, out var i) ? i : throw new MailboxException("ErrorItemNotFound", "The specified object was not found in the store.");

    public MailItem? FindItem(int key) { lock (_gate) return _items.GetValueOrDefault(key); }

    /// <summary>Adds an item as-is (seeding) or as a new draft/created item; logs a Create change.</summary>
    public MailItem AddItem(ItemKind kind, int folder, Action<MailItem> init, bool log = true)
    {
        lock (_gate)
        {
            RequireFolder(folder);
            var item = new MailItem { Key = _nextKey++, Kind = kind, FolderKey = folder };
            init(item);
            if (item.Created == default) item.Created = item.Received;
            if (string.IsNullOrEmpty(item.InternetMessageId)) item.InternetMessageId = $"<stub-{item.Key}@mail.example.com>";
            _items.Add(item.Key, item);
            if (log) Append(folder, item.Key, ChangeKind.Create);
            return item;
        }
    }

    public MailAttachment AddAttachment(int itemKey, string name, string contentType, byte[] content, bool inline = false, string? contentId = null)
    {
        lock (_gate)
        {
            var item = RequireItem(itemKey);
            var a = new MailAttachment
            {
                Key = item.Attachments.Count == 0 ? 1 : item.Attachments.Max(x => x.Key) + 1,
                Name = name, ContentType = contentType, Content = content, IsInline = inline, ContentId = contentId,
                LastModified = _now,
            };
            item.Attachments.Add(a);
            item.Version++;
            return a;
        }
    }

    /// <summary>Sends a message: stamps times, puts a copy in Sent Items when asked, removes the draft.</summary>
    public MailItem? Send(int draftKey, bool saveCopy)
    {
        lock (_gate)
        {
            var draft = RequireItem(draftKey);
            if (draft.To.Count + draft.Cc.Count + draft.Bcc.Count == 0)
                throw new MailboxException("ErrorInvalidRecipients", "At least one recipient isn't valid.");
            var at = Tick();
            draft.Sent = at; draft.Received = at; draft.IsDraft = false; draft.IsRead = true; draft.From ??= Owner;
            Outbox.Add(draft);
            if (!saveCopy || draft.DeleteAfterSubmit) { Remove(draftKey); return null; }
            Move(draftKey, RequireWellKnown(WellKnown.SentItems).Key);
            return draft;
        }
    }

    /// <summary>Every message that left the mailbox, in send order (lets tests assert what was actually sent).</summary>
    public List<MailItem> Outbox { get; } = new();

    public void SetRead(int key, bool isRead)
    {
        lock (_gate)
        {
            var i = RequireItem(key);
            if (i.IsRead == isRead) return;
            i.IsRead = isRead; i.Version++;
            Append(i.FolderKey, key, ChangeKind.ReadFlag);
        }
    }

    public void Update(int key, Action<MailItem> change)
    {
        lock (_gate)
        {
            var i = RequireItem(key);
            change(i); i.Version++;
            Append(i.FolderKey, key, ChangeKind.Update);
        }
    }

    public MailItem Move(int key, int toFolder)
    {
        lock (_gate)
        {
            var i = RequireItem(key);
            RequireFolder(toFolder);
            if (i.FolderKey == toFolder) return i;
            Append(i.FolderKey, key, ChangeKind.Delete);
            i.FolderKey = toFolder; i.Version++;
            Append(toFolder, key, ChangeKind.Create);
            return i;
        }
    }

    public void Remove(int key)
    {
        lock (_gate)
        {
            var i = RequireItem(key);
            _items.Remove(key);
            Append(i.FolderKey, key, ChangeKind.Delete);
        }
    }

    // ---------- change log ----------
    public long CurrentSeq { get { lock (_gate) return _seq; } }

    /// <summary>
    /// Net changes for a folder after <paramref name="sinceSeq"/>, collapsed per item the way a sync client sees
    /// them (create then delete = nothing; create then update = create).
    /// </summary>
    public IReadOnlyList<Change> ChangesSince(int folder, long sinceSeq)
    {
        lock (_gate)
        {
            var net = new Dictionary<int, Change>();
            var order = new List<int>();
            foreach (var c in _log.Where(c => c.FolderKey == folder && c.Seq > sinceSeq))
            {
                if (!net.TryGetValue(c.ItemKey, out var prev)) { net[c.ItemKey] = c; order.Add(c.ItemKey); continue; }
                net[c.ItemKey] = (prev.Kind, c.Kind) switch
                {
                    (ChangeKind.Create, ChangeKind.Delete) => c with { Kind = (ChangeKind)(-1) },
                    (ChangeKind.Create, _) => prev with { Seq = c.Seq },
                    ((ChangeKind)(-1), ChangeKind.Create) => c,
                    (ChangeKind.ReadFlag, ChangeKind.Update) => c,
                    (ChangeKind.Update, ChangeKind.ReadFlag) => prev with { Seq = c.Seq },
                    _ => c,
                };
            }
            return order.Select(k => net[k]).Where(c => (int)c.Kind >= 0).OrderBy(c => c.Seq).ToList();
        }
    }

    private void Append(int folder, int item, ChangeKind kind) => _log.Add(new Change(++_seq, folder, item, kind));
}
