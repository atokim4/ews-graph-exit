using EwsGraph.Compat;
using EwsGraph.Compat.Graph;
using Microsoft.Exchange.WebServices.Data;

namespace EwsGraph.Compat.Tests;

public class ODataTranslatorTests
{
    private static string? F(SearchFilter f, OrderByCollection? o = null) => ODataTranslator.Translate(f, o, TimeZoneInfo.Utc).Filter;

    [Fact]
    public void Maps_relational_and_text_filters_exactly()
    {
        Assert.Equal("isRead eq false", F(new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false)));
        Assert.Equal("contains(subject,'O''Brien')", F(new SearchFilter.ContainsSubstring(ItemSchema.Subject, "O'Brien")));
        Assert.Equal("startswith(subject,'Re:')", F(new SearchFilter.ContainsSubstring(ItemSchema.Subject, "Re:", ContainmentMode.Prefixed, ComparisonMode.IgnoreCase)));
        Assert.Equal("importance eq 'high'", F(new SearchFilter.IsEqualTo(ItemSchema.Importance, Importance.High)));
        Assert.Equal("from/emailAddress/address eq 'a@example.com'", F(new SearchFilter.IsEqualTo(EmailMessageSchema.From, "a@example.com")));
        Assert.Equal("receivedDateTime gt 2026-11-05T00:00:00Z",
            F(new SearchFilter.IsGreaterThan(ItemSchema.DateTimeReceived, new DateTime(2026, 11, 5, 0, 0, 0, DateTimeKind.Utc))));
    }

    [Fact]
    public void Unspecified_times_are_read_in_the_service_time_zone_like_EWS()
    {
        var tz = TimeZoneInfo.CreateCustomTimeZone("plus5", TimeSpan.FromHours(5), "plus5", "plus5");
        var q = ODataTranslator.Translate(new SearchFilter.IsLessThan(ItemSchema.DateTimeReceived, new DateTime(2026, 11, 5, 5, 0, 0)), null, tz);
        Assert.Equal("receivedDateTime lt 2026-11-05T00:00:00Z", q.Filter);
    }

    [Fact]
    public void Not_is_pushed_to_leaves_with_De_Morgan()
    {
        var f = new SearchFilter.Not(new SearchFilter.SearchFilterCollection(LogicalOperator.And,
            new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, true),
            new SearchFilter.IsGreaterThanOrEqualTo(ItemSchema.DateTimeReceived, new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc))));
        Assert.Equal("(isRead ne true or receivedDateTime lt 2026-01-01T00:00:00Z)", F(f));
    }

    [Fact]
    public void Orderby_with_filter_gets_the_leading_date_clause_Graph_requires()
    {
        var o = new OrderByCollection { { ItemSchema.DateTimeReceived, SortDirection.Descending } };
        var q = ODataTranslator.Translate(new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false), o, TimeZoneInfo.Utc);
        Assert.Equal("receivedDateTime ge 1900-01-01T00:00:00Z and (isRead eq false)", q.Filter);
        Assert.Equal("receivedDateTime desc", q.OrderBy);
    }

    [Theory]
    [InlineData("exact")]
    [InlineData("prefixonwords")]
    [InlineData("exists")]
    [InlineData("bitmask")]
    [InlineData("propvsprop")]
    [InlineData("sortsubjectwithfilter")]
    [InlineData("nofield")]
    public void Constructs_without_an_exact_Graph_form_are_refused(string kind)
    {
        SearchFilter f = kind switch
        {
            "exact" => new SearchFilter.ContainsSubstring(ItemSchema.Subject, "x", ContainmentMode.Substring, ComparisonMode.Exact),
            "prefixonwords" => new SearchFilter.ContainsSubstring(ItemSchema.Subject, "x", ContainmentMode.PrefixOnWords, ComparisonMode.IgnoreCase),
            "exists" => new SearchFilter.Exists(ItemSchema.Subject),
            "bitmask" => new SearchFilter.ExcludesBitmask(ItemSchema.Subject, 1),
            "propvsprop" => new SearchFilter.IsEqualTo(ItemSchema.DateTimeSent, ItemSchema.DateTimeReceived),
            "nofield" => new SearchFilter.IsGreaterThan(ItemSchema.Size, 1000),
            _ => new SearchFilter.IsEqualTo(EmailMessageSchema.IsRead, false),
        };
        var o = kind == "sortsubjectwithfilter" ? new OrderByCollection { { ItemSchema.Subject, SortDirection.Ascending } } : null;
        Assert.Throws<GraphUnsupportedException>(() => ODataTranslator.Translate(f, o, TimeZoneInfo.Utc));
    }

    [Fact]
    public void Extended_property_tags_compare_numerically()
    {
        Assert.True(Mapping.SameTag("Integer 0xe08", "Integer 0x0E08"));
        Assert.False(Mapping.SameTag("String 0xe08", "Integer 0x0E08"));
        Assert.Equal("a\nb\nc", Mapping.XmlNewlines("a\r\nb\rc"));
    }
}
