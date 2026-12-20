namespace Microsoft.Exchange.WebServices.Data;

public sealed class OrderByCollection : IEnumerable<KeyValuePair<PropertyDefinitionBase, SortDirection>>
{
    private readonly List<KeyValuePair<PropertyDefinitionBase, SortDirection>> _list = new();
    public void Add(PropertyDefinitionBase property, SortDirection direction) => _list.Add(new(property, direction));
    public void Clear() => _list.Clear();
    public int Count => _list.Count;
    public KeyValuePair<PropertyDefinitionBase, SortDirection> this[int index] => _list[index];
    public IEnumerator<KeyValuePair<PropertyDefinitionBase, SortDirection>> GetEnumerator() => _list.GetEnumerator();
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}

public abstract class ViewBase
{
    public PropertySet? PropertySet { get; set; }
}

public abstract class PagedView : ViewBase
{
    private int _pageSize;
    protected PagedView(int pageSize, int offset, OffsetBasePoint basePoint) { PageSize = pageSize; Offset = offset; OffsetBasePoint = basePoint; }

    public int PageSize
    {
        get => _pageSize;
        set => _pageSize = value > 0 ? value : throw new ArgumentException("The value must be greater than 0.", nameof(PageSize));
    }
    public int Offset { get; set; }
    public OffsetBasePoint OffsetBasePoint { get; set; }
}

public sealed class ItemView : PagedView
{
    public ItemView(int pageSize) : this(pageSize, 0, OffsetBasePoint.Beginning) { }
    public ItemView(int pageSize, int offset) : this(pageSize, offset, OffsetBasePoint.Beginning) { }
    public ItemView(int pageSize, int offset, OffsetBasePoint offsetBasePoint) : base(pageSize, offset, offsetBasePoint) { }
    public OrderByCollection OrderBy { get; } = new();
    public ItemTraversal Traversal { get; set; }
}

public sealed class FolderView : PagedView
{
    public FolderView(int pageSize) : this(pageSize, 0, OffsetBasePoint.Beginning) { }
    public FolderView(int pageSize, int offset) : this(pageSize, offset, OffsetBasePoint.Beginning) { }
    public FolderView(int pageSize, int offset, OffsetBasePoint offsetBasePoint) : base(pageSize, offset, offsetBasePoint) { }
    public FolderTraversal Traversal { get; set; }
}

public sealed class CalendarView : ViewBase
{
    public CalendarView(DateTime startDate, DateTime endDate) { StartDate = startDate; EndDate = endDate; }
    public CalendarView(DateTime startDate, DateTime endDate, int maxItemsReturned) : this(startDate, endDate) { MaxItemsReturned = maxItemsReturned; }
    public DateTime StartDate { get; set; }
    public DateTime EndDate { get; set; }
    public int? MaxItemsReturned { get; set; }
}
