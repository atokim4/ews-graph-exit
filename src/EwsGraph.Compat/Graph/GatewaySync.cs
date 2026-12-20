using System.Text;
using System.Text.Json;
using Microsoft.Exchange.WebServices.Data;
using G = Microsoft.Graph.Models;

namespace EwsGraph.Compat.Graph;

/// <summary>
/// SyncFolderItems on Graph messages/delta. The EWS sync state carries the Graph delta/next link plus a
/// created-time watermark, because Graph delta does not say whether an item is new or changed: an item created
/// after the watermark is reported as Create, anything else as Update. Read-flag flips therefore arrive as Update
/// (Graph has no read-flag-only change), and items moved into the folder arrive as Update.
/// </summary>
internal sealed partial class GraphGateway
{
    private sealed record SyncStateV1(string Link, long Watermark, bool Initial);
    private const string StatePrefix = "ewsgraph1:";

    public ChangeCollection<ItemChange> SyncFolderItems(FolderId folder, PropertySet set, IEnumerable<ItemId>? ignored, int max, SyncFolderItemsScope scope, string? syncState)
    {
        if (scope != SyncFolderItemsScope.NormalItems) throw new GraphUnsupportedException("SyncFolderItemsScope." + scope, "Graph delta does not return associated (FAI) items.");
        if (ignored?.Any() == true) throw new GraphUnsupportedException("SyncFolderItems:IgnoredItemIds", "Graph delta has no ignore list; filter the changes yourself.");
        if (max is < 1 or > 512) throw new ArgumentException("maxChangesReturned must be between 1 and 512.");
        if (IsCalendar(folder)) throw new GraphUnsupportedException("SyncFolderItems:Calendar", "Use Graph event delta (calendarView/delta) for calendars; not mapped yet.");

        var state = Decode(syncState);
        var (select, _, _) = set.BasePropertySet == BasePropertySet.IdOnly && set.Count == 0
            ? (new[] { "id", "changeKey" }, Array.Empty<string>(), false)
            : Mapping.MessageQuery(set, forBind: false);
        var selectWithCreated = select.Append("createdDateTime").Distinct().ToArray();
        var seg = FolderSegment(folder);
        void Prefer(Microsoft.Kiota.Abstractions.RequestConfiguration<Microsoft.Graph.Users.Item.MailFolders.Item.Messages.Delta.DeltaRequestBuilder.DeltaRequestBuilderGetQueryParameters> rc)
        {
            rc.Headers.Add("Prefer", $"odata.maxpagesize={max}");
            rc.QueryParameters.Select = selectWithCreated;
        }
        var delta = Run(() => state is null
            ? User.MailFolders[seg].Messages.Delta.GetAsDeltaGetResponseAsync(Prefer)
            : User.MailFolders[seg].Messages.Delta.WithUrl(state.Link).GetAsDeltaGetResponseAsync(rc => rc.Headers.Add("Prefer", $"odata.maxpagesize={max}")))!;

        var initial = state?.Initial ?? true;
        var watermark = state?.Watermark ?? 0;
        var values = delta.Value ?? new List<G.Message>();
        var ewsIds = ToEws(values.Select(v => v.Id!).ToList());
        var changes = new List<ItemChange>();
        var newWatermark = watermark;
        for (var k = 0; k < values.Count; k++)
        {
            var v = values[k];
            if (IsRemoved(v))
            {
                changes.Add(new ItemChange { ChangeType = ChangeType.Delete, Id = new ItemId(ewsIds[k]) });
                continue;
            }
            var created = v.CreatedDateTime?.UtcTicks ?? 0;
            newWatermark = Math.Max(newWatermark, created);
            var item = EmailMessage.Existing(_service);
            Mapping.Fill(item, v, ewsIds[k], select.ToHashSet(), Zone, FolderToEws);
            item.ClearDirty();
            var type = initial || created > watermark ? ChangeType.Create : ChangeType.Update;
            changes.Add(new ItemChange { ChangeType = type, Id = item.Id, Item = item });
        }
        var more = delta.OdataNextLink is not null;
        var link = delta.OdataNextLink ?? delta.OdataDeltaLink ?? throw new ServiceLocalException("Graph delta returned neither nextLink nor deltaLink.");
        var next = new SyncStateV1(link, newWatermark, initial && more);
        return new ChangeCollection<ItemChange>(changes, Encode(next), more);
    }

    private static bool IsRemoved(G.Message m) => m.AdditionalData?.ContainsKey("@removed") == true;

    private static string Encode(SyncStateV1 s) => StatePrefix + Convert.ToBase64String(Encoding.UTF8.GetBytes(JsonSerializer.Serialize(s)));

    private static SyncStateV1? Decode(string? s)
    {
        if (string.IsNullOrEmpty(s)) return null;
        if (!s.StartsWith(StatePrefix, StringComparison.Ordinal))
            throw new ServiceResponseException(ServiceError.ErrorInvalidSyncStateData,
                "This sync state was issued by EWS (or is corrupt). Graph cannot resume it: start a new sync with syncState = null once after migrating.", null, 0, null);
        try { return JsonSerializer.Deserialize<SyncStateV1>(Encoding.UTF8.GetString(Convert.FromBase64String(s[StatePrefix.Length..]))); }
        catch (Exception e) when (e is FormatException or JsonException)
        { throw new ServiceResponseException(ServiceError.ErrorInvalidSyncStateData, "Synchronization state data is corrupt or otherwise invalid.", null, 0, e); }
    }
}
