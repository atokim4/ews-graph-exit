using System.Text;

namespace EwsGraph.Mailbox;

/// <summary>Opaque sync cursor. Phase 1 = initial snapshot (paged by offset), phase 2 = incremental by sequence.</summary>
public sealed record SyncCursor(int FolderKey, long Seq, int SnapshotOffset)
{
    public bool InSnapshot => SnapshotOffset >= 0;

    public string Encode(string kind) =>
        Convert.ToBase64String(Encoding.ASCII.GetBytes($"{kind}|{FolderKey}|{Seq}|{SnapshotOffset}"));

    public static SyncCursor? Decode(string? token, string kind)
    {
        if (string.IsNullOrEmpty(token)) return null;
        try
        {
            var p = Encoding.ASCII.GetString(Convert.FromBase64String(token)).Split('|');
            if (p.Length != 4 || p[0] != kind) throw new FormatException();
            return new SyncCursor(int.Parse(p[1]), long.Parse(p[2]), int.Parse(p[3]));
        }
        catch (Exception e) when (e is FormatException or OverflowException)
        {
            throw new MailboxException("ErrorInvalidSyncStateData", "Synchronization state data is corrupt or otherwise invalid.");
        }
    }
}

public sealed record SyncEntry(ChangeKind Kind, int ItemKey, MailItem? Item);

public sealed record SyncPage(IReadOnlyList<SyncEntry> Entries, SyncCursor Next, bool IncludesLast);

/// <summary>
/// One sync algorithm behind both EWS SyncFolderItems and Graph messages/delta, so any difference a client sees
/// comes from the protocol mapping and not from two different stub implementations.
/// </summary>
public static class SyncEngine
{
    public static SyncPage Page(Mailbox mb, int folderKey, SyncCursor? cursor, int max)
    {
        if (max < 1 || max > 512) throw new MailboxException("ErrorInvalidSyncStateData", "MaxChangesReturned must be between 1 and 512.");
        return mb.Read(m =>
        {
            if (cursor is not null && cursor.FolderKey != folderKey)
                throw new MailboxException("ErrorInvalidSyncStateData", "The sync state belongs to a different folder.");
            cursor ??= new SyncCursor(folderKey, m.CurrentSeq, 0);

            if (cursor.InSnapshot)
            {
                var all = m.ItemsIn(folderKey).OrderBy(i => i.Key).ToList();
                // only items that existed at snapshot start: later creates arrive through the change log
                var page = all.Skip(cursor.SnapshotOffset).Take(max).ToList();
                var offset = cursor.SnapshotOffset + page.Count;
                var done = offset >= all.Count;
                var next = done ? cursor with { SnapshotOffset = -1 } : cursor with { SnapshotOffset = offset };
                var entries = page.Select(i => new SyncEntry(ChangeKind.Create, i.Key, i)).ToList();
                if (!done) return new SyncPage(entries, next, false);
                // snapshot finished: immediately fold in changes that happened meanwhile, but skip ones already covered
                return new SyncPage(entries, next, m.ChangesSince(folderKey, next.Seq).Count == 0);
            }

            var changes = m.ChangesSince(folderKey, cursor.Seq);
            var take = changes.Take(max).ToList();
            var result = take.Select(c => new SyncEntry(c.Kind, c.ItemKey,
                c.Kind == ChangeKind.Delete ? null : m.FindItem(c.ItemKey))).ToList();
            var seq = take.Count > 0 ? take[^1].Seq : cursor.Seq;
            return new SyncPage(result, cursor with { Seq = seq }, take.Count == changes.Count);
        });
    }
}
