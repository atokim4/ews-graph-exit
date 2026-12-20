using System.Collections;

namespace Microsoft.Exchange.WebServices.Data;

public sealed class FindItemsResults<TItem> : IEnumerable<TItem> where TItem : Item
{
    internal FindItemsResults(List<TItem> items, int totalCount, bool moreAvailable, int? nextPageOffset)
    { Items = items.AsReadOnly(); TotalCount = totalCount; MoreAvailable = moreAvailable; NextPageOffset = nextPageOffset; }
    public System.Collections.ObjectModel.ReadOnlyCollection<TItem> Items { get; }
    public int TotalCount { get; }
    public bool MoreAvailable { get; }
    public int? NextPageOffset { get; }
    public IEnumerator<TItem> GetEnumerator() => Items.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public sealed class FindFoldersResults : IEnumerable<Folder>
{
    internal FindFoldersResults(List<Folder> folders, int totalCount, bool moreAvailable, int? nextPageOffset)
    { Folders = folders.AsReadOnly(); TotalCount = totalCount; MoreAvailable = moreAvailable; NextPageOffset = nextPageOffset; }
    public System.Collections.ObjectModel.ReadOnlyCollection<Folder> Folders { get; }
    public int TotalCount { get; }
    public bool MoreAvailable { get; }
    public int? NextPageOffset { get; }
    public IEnumerator<Folder> GetEnumerator() => Folders.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

public abstract class Change
{
    public ChangeType ChangeType { get; internal set; }
    public ServiceId? Id { get; internal set; }
}

public sealed class ItemChange : Change
{
    public Item? Item { get; internal set; }
    public ItemId ItemId => (ItemId)Id!;
    /// <summary>Only meaningful for ReadFlagChange. Graph delta never yields ReadFlagChange (see README).</summary>
    public bool IsRead { get; internal set; }
}

public sealed class ChangeCollection<TChange> : IEnumerable<TChange> where TChange : Change
{
    private readonly List<TChange> _changes;
    internal ChangeCollection(List<TChange> changes, string syncState, bool more) { _changes = changes; SyncState = syncState; MoreChangesAvailable = more; }
    public int Count => _changes.Count;
    public TChange this[int index] => _changes[index];
    public string SyncState { get; }
    public bool MoreChangesAvailable { get; }
    public IEnumerator<TChange> GetEnumerator() => _changes.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
