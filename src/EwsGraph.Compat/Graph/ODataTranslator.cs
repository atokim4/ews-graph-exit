using System.Globalization;
using Microsoft.Exchange.WebServices.Data;

namespace EwsGraph.Compat.Graph;

/// <summary>Result of translating an EWS filter + sort to Graph query options.</summary>
internal sealed record ODataQuery(string? Filter, string? OrderBy);

/// <summary>
/// EWS SearchFilter / OrderBy to OData. Rules:
/// 1. Every construct either has an exact Graph equivalent or throws <see cref="GraphUnsupportedException"/>;
///    nothing is approximated, so a call can't silently return a superset or subset.
/// 2. Graph's messages rule (orderby properties must lead the filter, in order) is satisfied by prefixing a
///    tautology for date properties (receivedDateTime ge 1900-01-01...), which keeps results identical.
/// </summary>
internal static class ODataTranslator
{
    private static readonly DateTime Floor = new(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc);

    public static ODataQuery Translate(SearchFilter? filter, OrderByCollection? orderBy, TimeZoneInfo serviceZone)
    {
        var f = filter is null ? null : Expr(filter, serviceZone, negate: false);
        var sorts = (orderBy ?? new OrderByCollection()).Select(kv =>
        {
            var p = Prop(kv.Key, "OrderBy");
            return (Path: p.GraphPath!, Desc: kv.Value == SortDirection.Descending, Def: p);
        }).ToList();
        string? order = sorts.Count == 0 ? null : string.Join(",", sorts.Select(s => s.Path + (s.Desc ? " desc" : "")));
        if (f is not null && sorts.Count > 0)
        {
            var leading = new List<string>();
            foreach (var s in sorts)
            {
                if (s.Def.ValueType != typeof(DateTime))
                    throw new GraphUnsupportedException("OrderBy+Filter:" + s.Def.Name,
                        "Graph requires $orderby properties to also lead the $filter; the shim can only add that safely for date properties. Sort by a date, or sort the page locally.");
                leading.Add($"{s.Path} ge {Floor:yyyy-MM-dd'T'HH:mm:ss'Z'}");
            }
            f = string.Join(" and ", leading) + " and (" + f + ")";
        }
        return new ODataQuery(f, order);
    }

    private static PropertyDefinition Prop(PropertyDefinitionBase? def, string where)
    {
        if (def is not PropertyDefinition p) throw new GraphUnsupportedException(where + ":ExtendedProperty", "Extended (MAPI) properties are not mapped by the shim.");
        if (p.GraphPath is null) throw new GraphUnsupportedException(where + ":" + p.Name, $"Graph v1.0 cannot filter or sort messages on {p.Name}.");
        return p;
    }

    private static string Expr(SearchFilter f, TimeZoneInfo zone, bool negate)
    {
        switch (f)
        {
            case SearchFilter.SearchFilterCollection c:
            {
                if (c.Count == 0) throw new GraphUnsupportedException("EmptySearchFilterCollection", "An empty filter collection has no OData form; pass null instead.");
                // De Morgan keeps negation on leaves, where it has an exact operator form
                var and = c.LogicalOperator == LogicalOperator.And ^ negate;
                var parts = c.Select(x => Expr(x, zone, negate)).ToList();
                return parts.Count == 1 ? parts[0] : "(" + string.Join(and ? " and " : " or ", parts) + ")";
            }
            case SearchFilter.Not n:
                return Expr(n.SearchFilter ?? throw new ArgumentException("Not filter without inner filter."), zone, !negate);
            case SearchFilter.RelationalFilter r:
            {
                var p = Prop(r.PropertyDefinition, r.GetType().Name);
                if (r.OtherPropertyDefinition is not null)
                    throw new GraphUnsupportedException(r.GetType().Name + ":PropertyToProperty", "OData on messages cannot compare two properties.");
                return $"{p.GraphPath} {(negate ? r.NegatedOperator : r.ODataOperator)} {Literal(p, r.Value, zone)}";
            }
            case SearchFilter.ContainsSubstring cs:
            {
                var p = Prop(cs.PropertyDefinition, "ContainsSubstring");
                if (p.ValueType != typeof(string) && p.ValueType != typeof(EmailAddress))
                    throw new GraphUnsupportedException("ContainsSubstring:" + p.Name, "Substring match is only mapped for text properties.");
                if (cs.ComparisonMode != ComparisonMode.IgnoreCase)
                    throw new GraphUnsupportedException("ContainsSubstring:ComparisonMode." + cs.ComparisonMode,
                        "Graph string matching is case-insensitive and does not fold diacritics, so only ComparisonMode.IgnoreCase is exact. Use IgnoreCase and post-filter the page if you need case-sensitive matches.");
                var lit = Quote(cs.Value ?? "");
                var expr = cs.ContainmentMode switch
                {
                    ContainmentMode.Substring => $"contains({p.GraphPath},{lit})",
                    ContainmentMode.Prefixed => $"startswith({p.GraphPath},{lit})",
                    ContainmentMode.FullString => $"{p.GraphPath} eq {lit}",
                    _ => throw new GraphUnsupportedException("ContainsSubstring:ContainmentMode." + cs.ContainmentMode,
                        "Graph has no word-prefix or exact-phrase matching in $filter ($search is a different, ranked engine)."),
                };
                return negate ? (cs.ContainmentMode == ContainmentMode.FullString ? $"{p.GraphPath} ne {lit}" : $"not {expr}") : expr;
            }
            case SearchFilter.Exists e:
                throw new GraphUnsupportedException("Exists:" + (e.PropertyDefinition?.Name ?? "?"), "Graph $filter has no property-existence test for message properties.");
            case SearchFilter.ExcludesBitmask:
                throw new GraphUnsupportedException("ExcludesBitmask", "Bitmask filters apply to MAPI properties that Graph does not expose in $filter.");
            default:
                throw new GraphUnsupportedException(f.GetType().Name, "Unknown filter type.");
        }
    }

    internal static string Quote(string s) => "'" + s.Replace("'", "''") + "'";

    private static string Literal(PropertyDefinition p, object? value, TimeZoneInfo zone)
    {
        if (value is null) throw new GraphUnsupportedException("Filter:NullValue:" + p.Name, "Comparing to null has no exact $filter form for this property.");
        if (p.ValueType == typeof(DateTime))
        {
            var d = value switch
            {
                DateTime dt => dt.Kind switch
                {
                    DateTimeKind.Utc => dt,
                    DateTimeKind.Local => dt.ToUniversalTime(),
                    _ => TimeZoneInfo.ConvertTimeToUtc(dt, zone), // EWS reads unspecified times in the service time zone
                },
                DateTimeOffset o => o.UtcDateTime,
                string s => DateTime.Parse(s, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal),
                _ => throw new ArgumentException($"{p.Name} needs a DateTime value."),
            };
            return d.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
        }
        if (p.ValueType == typeof(bool)) return Convert.ToBoolean(value, CultureInfo.InvariantCulture) ? "true" : "false";
        if (p.ValueType == typeof(Importance)) return Quote((value is Importance i ? i.ToString() : value.ToString()!).ToLowerInvariant());
        if (p.ValueType == typeof(int)) return Convert.ToInt32(value, CultureInfo.InvariantCulture).ToString(CultureInfo.InvariantCulture);
        return Quote(value switch { EmailAddress a => a.Address ?? "", _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "" });
    }
}
