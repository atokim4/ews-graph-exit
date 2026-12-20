using Microsoft.Exchange.WebServices.Data;
using G = Microsoft.Graph.Models;

namespace EwsGraph.Compat.Graph;

internal sealed partial class GraphGateway
{
    public T BindFolder<T>(FolderId id, PropertySet set) where T : Folder
    {
        if (IsCalendar(id))
        {
            var cal = Run(() => User.Calendar.GetAsync())!;
            var cf = new CalendarFolder(_service) { Id = new FolderId(ToEws(cal.Id!), cal.ChangeKey), BoundAs = id };
            cf.SetLoaded(FolderSchema.DisplayName, cal.Name);
            cf.SetLoaded(FolderSchema.FolderClass, "IPF.Appointment");
            // Graph calendars expose no item counts; TotalCount stays unloaded (reading it throws, as in EWS for unloaded props)
            return cf as T ?? throw new ServiceLocalException($"The folder type returned by the service (CalendarFolder) isn't compatible with the requested folder type ({typeof(T).Name}).");
        }
        if (typeof(T) == typeof(CalendarFolder))
            throw new ServiceLocalException("The folder type returned by the service (Folder) isn't compatible with the requested folder type (CalendarFolder).");
        var seg = FolderSegment(id);
        var g = Run(() => User.MailFolders[seg].GetAsync())!;
        var f = MapFolder(g, ToEws(g.Id!));
        f.BoundAs = id;
        return (T)f;
    }

    public void LoadFolder(Folder folder, PropertySet set)
    {
        var fresh = BindFolder<Folder>(folder.BoundAs ?? folder.Id, set);
        foreach (var p in new[] { FolderSchema.DisplayName, FolderSchema.TotalCount, FolderSchema.UnreadCount, FolderSchema.ChildFolderCount, FolderSchema.FolderClass, FolderSchema.ParentFolderId })
            if (fresh.TryGetProperty<object>(p, out var v)) folder.SetLoaded(p, v);
    }

    private Folder MapFolder(G.MailFolder g, string ewsId)
    {
        var f = new Folder(_service) { Id = new FolderId(ewsId, null) };
        f.SetLoaded(FolderSchema.DisplayName, g.DisplayName ?? "");
        f.SetLoaded(FolderSchema.TotalCount, g.TotalItemCount ?? 0);
        f.SetLoaded(FolderSchema.UnreadCount, g.UnreadItemCount ?? 0);
        f.SetLoaded(FolderSchema.ChildFolderCount, g.ChildFolderCount ?? 0);
        // Graph v1.0 mailFolder has no folder class; mailFolders only ever returns mail folders
        f.SetLoaded(FolderSchema.FolderClass, "IPF.Note");
        if (g.ParentFolderId is not null) f.SetLoaded(FolderSchema.ParentFolderId, new FolderId(ToEws(g.ParentFolderId), null));
        return f;
    }

    public FindFoldersResults FindFolders(FolderId parent, SearchFilter? filter, FolderView view)
    {
        if (view.Traversal == FolderTraversal.SoftDeleted) throw new GraphUnsupportedException("FolderTraversal.SoftDeleted", "Graph does not list soft-deleted folders.");
        if (IsCalendar(parent)) throw new GraphUnsupportedException("FindFolders:Calendar", "Graph calendars have no child folders; list /calendars instead.");
        string? nameEq = null;
        if (filter is not null)
        {
            if (filter is SearchFilter.IsEqualTo { PropertyDefinition: var pd, Value: string v } && pd == FolderSchema.DisplayName) nameEq = v;
            else throw new GraphUnsupportedException("FindFolders:Filter", "Only IsEqualTo(FolderSchema.DisplayName, name) is mapped for folder searches.");
        }
        var all = new List<G.MailFolder>();
        var root = FolderSegment(parent);
        var queue = new Queue<string>(new[] { root });
        while (queue.Count > 0)
        {
            var seg = queue.Dequeue();
            var children = ListChildren(seg);
            foreach (var c in children)
            {
                all.Add(c);
                if (view.Traversal == FolderTraversal.Deep && (c.ChildFolderCount ?? 0) > 0) queue.Enqueue(c.Id!);
            }
        }
        // EWS deep traversal is depth-first in folder-tree order; rebuild that order from parent links
        var ordered = view.Traversal == FolderTraversal.Deep ? DepthFirst(all, all.Where(f => !all.Any(p => p.Id == f.ParentFolderId)).ToList()) : all;
        if (nameEq is not null) ordered = ordered.Where(f => string.Equals(f.DisplayName, nameEq, StringComparison.OrdinalIgnoreCase)).ToList();
        var page = ordered.Skip(view.Offset).Take(view.PageSize).ToList();
        var ids = ToEws(page.Select(f => f.Id!).Concat(page.Where(f => f.ParentFolderId is not null).Select(f => f.ParentFolderId!)).ToList());
        var folders = page.Select((f, k) => MapFolder(f, ids[k])).ToList();
        var end = view.Offset + page.Count;
        var more = end < ordered.Count;
        return new FindFoldersResults(folders, ordered.Count, more, more ? end : null);
    }

    private static List<G.MailFolder> DepthFirst(List<G.MailFolder> all, List<G.MailFolder> level)
    {
        var result = new List<G.MailFolder>();
        foreach (var f in level)
        {
            result.Add(f);
            result.AddRange(DepthFirst(all, all.Where(c => c.ParentFolderId == f.Id).ToList()));
        }
        return result;
    }

    private List<G.MailFolder> ListChildren(string seg)
    {
        var list = new List<G.MailFolder>();
        var resp = Run(() => User.MailFolders[seg].ChildFolders.GetAsync(rc => rc.QueryParameters.Top = 100));
        while (resp is not null)
        {
            list.AddRange(resp.Value ?? new());
            if (resp.OdataNextLink is not { } next) break;
            resp = Run(() => User.MailFolders[seg].ChildFolders.WithUrl(next).GetAsync());
        }
        return list;
    }

    public FindItemsResults<Appointment> FindAppointments(FolderId calendar, CalendarView view)
    {
        string? calRest = IsCalendar(calendar) ? null : ToRest(calendar.UniqueId);
        var start = ToUtc(view.StartDate).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'");
        var end = ToUtc(view.EndDate).ToString("yyyy-MM-dd'T'HH:mm:ss'Z'");
        var events = new List<G.Event>();
        var top = Math.Min(view.MaxItemsReturned is int mx ? mx + 1 : 1000, 1000);
        void Configure(Microsoft.Kiota.Abstractions.RequestConfiguration<Microsoft.Graph.Users.Item.CalendarView.CalendarViewRequestBuilder.CalendarViewRequestBuilderGetQueryParameters> rc)
        {
            rc.QueryParameters.StartDateTime = start; rc.QueryParameters.EndDateTime = end;
            rc.QueryParameters.Top = top; rc.QueryParameters.Orderby = new[] { "start/dateTime" };
            rc.QueryParameters.Select = EventSelect;
            rc.Headers.Add("Prefer", "outlook.timezone=\"UTC\"");
        }
        G.EventCollectionResponse? resp = calRest is null
            ? Run(() => User.CalendarView.GetAsync(Configure))
            : Run(() => User.Calendars[calRest].CalendarView.GetAsync(rc =>
            {
                rc.QueryParameters.StartDateTime = start; rc.QueryParameters.EndDateTime = end;
                rc.QueryParameters.Top = top; rc.QueryParameters.Orderby = new[] { "start/dateTime" };
                rc.QueryParameters.Select = EventSelect;
                rc.Headers.Add("Prefer", "outlook.timezone=\"UTC\"");
            }));
        while (resp is not null)
        {
            events.AddRange(resp.Value ?? new());
            if (resp.OdataNextLink is not { } next) break;
            resp = Run(() => User.CalendarView.WithUrl(next).GetAsync(rc => rc.Headers.Add("Prefer", "outlook.timezone=\"UTC\"")));
        }
        if (view.MaxItemsReturned is int max && events.Count > max)
            throw new ServiceResponseException(ServiceError.ErrorInvalidRequest,
                "The calendar view has more items than MaxItemsReturned allows (EWS: ErrorCalendarViewRangeTooBig).", null, 0, null);
        var ids = ToEws(events.Select(e => e.Id!).ToList());
        var items = events.Select((e, k) => MapEvent(e, ids[k])).ToList();
        return new FindItemsResults<Appointment>(items, items.Count, false, null);
    }

    private DateTime ToUtc(DateTime d) => d.Kind switch
    {
        DateTimeKind.Utc => d,
        DateTimeKind.Local => d.ToUniversalTime(),
        _ => TimeZoneInfo.ConvertTimeToUtc(d, Zone),
    };
}
