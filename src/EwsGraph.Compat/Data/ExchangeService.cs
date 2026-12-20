using EwsGraph.Compat;
using EwsGraph.Compat.Graph;

namespace Microsoft.Exchange.WebServices.Data;

/// <summary>
/// Same shape as the EWS Managed API ExchangeService. Requests go to Microsoft Graph once
/// <see cref="ExchangeServiceGraphExtensions.UseMicrosoftGraph"/> has been called; Url is kept for compatibility only.
/// </summary>
public sealed class ExchangeService
{
    private GraphGateway? _gateway;
    private GraphCompatOptions? _options;

    public ExchangeService() : this(ExchangeVersion.Exchange2013_SP1, TimeZoneInfo.Local) { }
    public ExchangeService(ExchangeVersion requestedServerVersion) : this(requestedServerVersion, TimeZoneInfo.Local) { }
    public ExchangeService(TimeZoneInfo timeZone) : this(ExchangeVersion.Exchange2013_SP1, timeZone) { }
    public ExchangeService(ExchangeVersion requestedServerVersion, TimeZoneInfo timeZone)
    { RequestedServerVersion = requestedServerVersion; TimeZone = timeZone; }

    public ExchangeVersion RequestedServerVersion { get; }
    public TimeZoneInfo TimeZone { get; }
    /// <summary>Ignored by the shim (Graph endpoint comes from GraphCompatOptions.BaseUrl).</summary>
    public Uri? Url { get; set; }
    public ExchangeCredentials? Credentials { get; set; }
    public ImpersonatedUserId? ImpersonatedUserId { get; set; }
    public bool UseDefaultCredentials { get; set; }
    public string? UserAgent { get; set; }
    public int Timeout { get; set; } = 100000;
    public bool TraceEnabled { get; set; }
    public bool PreAuthenticate { get; set; }
    public bool AcceptGzipEncoding { get; set; } = true;
    public IDictionary<string, string> HttpHeaders { get; } = new Dictionary<string, string>();

    internal string? AutodiscoverAddress { get; private set; }

    /// <summary>No autodiscover on Graph: records the address as the target mailbox and sets nothing else.</summary>
    public void AutodiscoverUrl(string emailAddress) => AutodiscoverAddress = emailAddress;
    public void AutodiscoverUrl(string emailAddress, Func<string, bool> validateRedirectionUrlCallback) => AutodiscoverAddress = emailAddress;

    internal void Configure(GraphCompatOptions options) { _options = options; _gateway = null; }

    internal GraphGateway Gateway
    {
        get
        {
            if (_gateway is not null) return _gateway;
            if (_options is null)
                throw new ServiceLocalException("This ExchangeService is the EWS-to-Graph shim: call service.UseMicrosoftGraph(options) before making requests.");
            if (UseDefaultCredentials)
                throw new GraphUnsupportedException("UseDefaultCredentials", "Windows integrated auth does not exist on Graph; supply an OAuth token provider.");
            return _gateway = new GraphGateway(this, _options);
        }
    }

    // ---------- items ----------
    // EWS declares these with ViewBase: an ItemView pages messages, a CalendarView expands appointments.
    public FindItemsResults<Item> FindItems(WellKnownFolderName parentFolderName, ViewBase view) => FindItems(new FolderId(parentFolderName), view);
    public FindItemsResults<Item> FindItems(FolderId parentFolderId, ViewBase view) => FindItemsCore(parentFolderId, null, view);
    public FindItemsResults<Item> FindItems(WellKnownFolderName parentFolderName, SearchFilter searchFilter, ViewBase view) => FindItems(new FolderId(parentFolderName), searchFilter, view);
    public FindItemsResults<Item> FindItems(FolderId parentFolderId, SearchFilter searchFilter, ViewBase view) => FindItemsCore(parentFolderId, searchFilter, view);

    private FindItemsResults<Item> FindItemsCore(FolderId folder, SearchFilter? filter, ViewBase view)
    {
        switch (view)
        {
            case ItemView iv: return Gateway.FindItems(folder, filter, iv);
            case CalendarView cv when filter is null:
                var a = Gateway.FindAppointments(folder, cv);
                return new FindItemsResults<Item>(a.Items.Cast<Item>().ToList(), a.TotalCount, a.MoreAvailable, a.NextPageOffset);
            case CalendarView:
                throw new GraphUnsupportedException("FindItems:CalendarView+SearchFilter", "EWS rejects restrictions on calendar views as well; filter the expanded appointments locally.");
            default:
                throw new ArgumentException("FindItems needs an ItemView or a CalendarView.", nameof(view));
        }
    }

    public FindItemsResults<Item> FindItems(FolderId parentFolderId, string queryString, ViewBase view) =>
        throw new GraphUnsupportedException("FindItems:AQS", "AQS query strings have no exact Graph equivalent ($search ranks and caps results). Rewrite as a SearchFilter.");
    public FindItemsResults<Item> FindItems(WellKnownFolderName parentFolderName, string queryString, ViewBase view) => FindItems(new FolderId(parentFolderName), queryString, view);

    public FindItemsResults<Appointment> FindAppointments(WellKnownFolderName parentFolderName, CalendarView calendarView) => FindAppointments(new FolderId(parentFolderName), calendarView);
    public FindItemsResults<Appointment> FindAppointments(FolderId parentFolderId, CalendarView calendarView) => Gateway.FindAppointments(parentFolderId, calendarView);

    public void LoadPropertiesForItems(IEnumerable<Item> items, PropertySet propertySet)
    {
        foreach (var i in items) i.Load(propertySet); // one GET per item: Graph has no multi-get outside $batch
    }

    // ---------- folders ----------
    public FindFoldersResults FindFolders(WellKnownFolderName parentFolderName, FolderView view) => FindFolders(new FolderId(parentFolderName), view);
    public FindFoldersResults FindFolders(FolderId parentFolderId, FolderView view) => Gateway.FindFolders(parentFolderId, null, view);
    public FindFoldersResults FindFolders(WellKnownFolderName parentFolderName, SearchFilter searchFilter, FolderView view) => FindFolders(new FolderId(parentFolderName), searchFilter, view);
    public FindFoldersResults FindFolders(FolderId parentFolderId, SearchFilter searchFilter, FolderView view) => Gateway.FindFolders(parentFolderId, searchFilter, view);

    // ---------- sync ----------
    public ChangeCollection<ItemChange> SyncFolderItems(FolderId syncFolderId, PropertySet propertySet, IEnumerable<ItemId>? ignoredItemIds,
        int maxChangesReturned, SyncFolderItemsScope syncScope, string? syncState) =>
        Gateway.SyncFolderItems(syncFolderId, propertySet, ignoredItemIds, maxChangesReturned, syncScope, syncState);
}
