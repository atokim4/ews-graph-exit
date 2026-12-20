using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;

namespace EwsGraph.Mailbox;

/// <summary>Canonical item properties. EWS FieldURIs and Graph OData names both map onto these.</summary>
public enum Prop { Subject, Received, Sent, Created, IsRead, Importance, HasAttachments, FromAddress, Categories, Start, End, Location, ItemClass, Size, InternetMessageId, IsDraft }

public abstract record Filter;
public enum CmpOp { Eq, Ne, Gt, Ge, Lt, Le }
public sealed record Compare(Prop Prop, CmpOp Op, object Value) : Filter;
public enum TextMode { FullString, Prefixed, Substring }
public sealed record ContainsText(Prop Prop, string Value, TextMode Mode, bool IgnoreCase) : Filter;
public sealed record And(IReadOnlyList<Filter> Items) : Filter;
public sealed record Or(IReadOnlyList<Filter> Items) : Filter;
public sealed record Not(Filter Inner) : Filter;
public sealed record Exists(Prop Prop) : Filter;

public sealed record Sort(Prop Prop, bool Descending);

public static class Query
{
    public static object? Get(MailItem i, Prop p) => p switch
    {
        Prop.Subject => i.Subject,
        Prop.Received => i.Received,
        Prop.Sent => i.Sent,
        Prop.Created => i.Created,
        Prop.IsRead => i.IsRead,
        Prop.Importance => i.Importance,
        Prop.HasAttachments => i.Attachments.Any(a => !a.IsInline),
        Prop.FromAddress => i.From?.Address,
        Prop.Categories => i.Categories,
        Prop.Start => i.Start,
        Prop.End => i.End,
        Prop.Location => i.Location,
        Prop.ItemClass => i.Kind == ItemKind.Event ? "IPM.Appointment" : "IPM.Note",
        Prop.Size => i.Size,
        Prop.InternetMessageId => i.InternetMessageId,
        Prop.IsDraft => i.IsDraft,
        _ => throw new ArgumentOutOfRangeException(nameof(p)),
    };

    public static bool Matches(MailItem i, Filter f) => f switch
    {
        And a => a.Items.All(x => Matches(i, x)),
        Or o => o.Items.Any(x => Matches(i, x)),
        Not n => !Matches(i, n.Inner),
        Exists e => Get(i, e.Prop) is not null,
        ContainsText c => Contains(Get(i, c.Prop), c),
        Compare c => CompareValues(Get(i, c.Prop), c.Op, c.Value),
        _ => throw new NotSupportedException(f.GetType().Name),
    };

    private static bool Contains(object? actual, ContainsText c)
    {
        var cmp = c.IgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (actual is IEnumerable<string> list) return list.Any(s => Contains(s, c));
        if (actual is not string s0) return false;
        return c.Mode switch
        {
            TextMode.FullString => string.Equals(s0, c.Value, cmp),
            TextMode.Prefixed => s0.StartsWith(c.Value, cmp),
            _ => s0.Contains(c.Value, cmp),
        };
    }

    private static bool CompareValues(object? actual, CmpOp op, object value)
    {
        if (actual is IEnumerable<string> list && value is string sv)
            return op == CmpOp.Eq ? list.Any(x => string.Equals(x, sv, StringComparison.OrdinalIgnoreCase))
                 : op == CmpOp.Ne && !list.Any(x => string.Equals(x, sv, StringComparison.OrdinalIgnoreCase));
        int r;
        switch (actual)
        {
            case null: return op == CmpOp.Ne;
            case string s: r = string.Compare(s, Convert.ToString(value, CultureInfo.InvariantCulture), StringComparison.OrdinalIgnoreCase); break;
            case bool b: r = b.CompareTo(Convert.ToBoolean(value, CultureInfo.InvariantCulture)); break;
            case int n: r = n.CompareTo(Convert.ToInt32(value, CultureInfo.InvariantCulture)); break;
            case DateTimeOffset d: r = d.CompareTo(value is DateTimeOffset dv ? dv : DateTimeOffset.Parse(Convert.ToString(value, CultureInfo.InvariantCulture)!, CultureInfo.InvariantCulture)); break;
            default: throw new NotSupportedException(actual.GetType().Name);
        }
        return op switch { CmpOp.Eq => r == 0, CmpOp.Ne => r != 0, CmpOp.Gt => r > 0, CmpOp.Ge => r >= 0, CmpOp.Lt => r < 0, _ => r <= 0 };
    }

    public static IEnumerable<MailItem> Apply(IEnumerable<MailItem> items, Filter? filter, IReadOnlyList<Sort> sort)
    {
        var q = filter is null ? items : items.Where(i => Matches(i, filter));
        IOrderedEnumerable<MailItem>? o = null;
        foreach (var s in sort)
        {
            Func<MailItem, object?> key = i => Get(i, s.Prop);
            o = o is null
                ? (s.Descending ? q.OrderByDescending(key, ValueComparer.Instance) : q.OrderBy(key, ValueComparer.Instance))
                : (s.Descending ? o.ThenByDescending(key, ValueComparer.Instance) : o.ThenBy(key, ValueComparer.Instance));
        }
        // stable tiebreak so EWS and Graph pages line up deterministically
        return o is null ? q.OrderByDescending(i => i.Received).ThenBy(i => i.Key) : o.ThenBy(i => i.Key);
    }

    private sealed class ValueComparer : IComparer<object?>
    {
        public static readonly ValueComparer Instance = new();
        public int Compare(object? x, object? y) => (x, y) switch
        {
            (null, null) => 0, (null, _) => -1, (_, null) => 1,
            (string a, string b) => string.Compare(a, b, StringComparison.OrdinalIgnoreCase),
            (IComparable a, _) => a.CompareTo(y),
            _ => 0,
        };
    }

    /// <summary>Shared HTML to text conversion (both stubs use it, so body-type conversion is not a parity variable).</summary>
    public static string HtmlToText(string html)
    {
        var s = Regex.Replace(html, @"<(br|/p|/div)\s*/?>", "\r\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, "<[^>]+>", "");
        return WebUtility.HtmlDecode(s).Trim();
    }

    public static string TextToHtml(string text) =>
        "<html><body>" + WebUtility.HtmlEncode(text).Replace("\r\n", "<br>") + "</body></html>";
}
