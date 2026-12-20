using System.Net;
using System.Net.Http.Headers;
using System.Net.Http.Json;
using System.Text.Json.Nodes;
using EwsGraph.Mailbox;
using EwsGraph.Stubs.Graph;

namespace EwsGraph.Tests;

public class GraphStubTests : IAsyncLifetime
{
    private GraphStubServer _stub = null!;
    private HttpClient _http = null!;

    public async System.Threading.Tasks.Task InitializeAsync()
    {
        _stub = await GraphStubServer.StartAsync(Seed.Create());
        _http = new HttpClient { BaseAddress = new Uri(_stub.BaseUrl + "/") };
        _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", GraphStubServer.Token);
    }

    public async System.Threading.Tasks.Task DisposeAsync() { _http.Dispose(); await _stub.DisposeAsync(); }

    private async Task<(HttpStatusCode, JsonObject?)> Get(string url)
    {
        var r = await _http.GetAsync(url);
        var text = await r.Content.ReadAsStringAsync();
        return (r.StatusCode, text.Length == 0 ? null : JsonNode.Parse(text)!.AsObject());
    }

    [Fact]
    public async System.Threading.Tasks.Task Default_page_is_10_and_nextLink_pages_through_everything()
    {
        var (s, o) = await Get("me/mailFolders/inbox/messages?$count=true");
        Assert.Equal(HttpStatusCode.OK, s);
        Assert.Equal(10, o!["value"]!.AsArray().Count);
        var total = (int)o["@odata.count"]!;
        var seen = 10;
        var next = (string?)o["@odata.nextLink"];
        while (next is not null)
        {
            (_, o) = await Get(next);
            seen += o!["value"]!.AsArray().Count;
            next = (string?)o["@odata.nextLink"];
        }
        Assert.Equal(total, seen);
    }

    [Fact]
    public async System.Threading.Tasks.Task Orderby_not_leading_the_filter_is_InefficientFilter()
    {
        var (s, o) = await Get("me/mailFolders/inbox/messages?$filter=isRead eq false&$orderby=receivedDateTime desc");
        Assert.Equal(HttpStatusCode.BadRequest, s);
        Assert.Equal("InefficientFilter", (string?)o!["error"]!["code"]);
        (s, _) = await Get("me/mailFolders/inbox/messages?$filter=receivedDateTime ge 1900-01-01T00:00:00Z and isRead eq false&$orderby=receivedDateTime desc");
        Assert.Equal(HttpStatusCode.OK, s);
    }

    [Fact]
    public async System.Threading.Tasks.Task Ews_format_ids_are_rejected_in_urls_and_translate_fixes_them()
    {
        var ews = Ids.EwsItemId(10);
        Assert.Contains('/', ews);
        var (s, o) = await Get("me/messages/" + Uri.EscapeDataString(ews));
        Assert.Equal(HttpStatusCode.BadRequest, s);
        Assert.Equal("ErrorInvalidIdMalformed", (string?)o!["error"]!["code"]);

        var t = await _http.PostAsJsonAsync("me/translateExchangeIds", new { inputIds = new[] { ews }, sourceIdType = "ewsId", targetIdType = "restId" });
        var rest = (string)JsonNode.Parse(await t.Content.ReadAsStringAsync())!["value"]![0]!["targetId"]!;
        (s, o) = await Get("me/messages/" + rest);
        Assert.Equal(HttpStatusCode.OK, s);
        Assert.Equal(rest, (string?)o!["id"]);
    }

    [Fact]
    public async System.Threading.Tasks.Task Delta_reports_read_flip_as_plain_item_and_delete_as_removed()
    {
        var (_, o) = await Get("me/mailFolders/inbox/messages/delta");
        string? delta = null;
        while (delta is null)
        {
            delta = (string?)o!["@odata.deltaLink"];
            if (delta is null) (_, o) = await Get((string)o["@odata.nextLink"]!);
        }
        var inbox = _stub.Mailbox.Read(m => m.ItemsIn(m.RequireWellKnown(WellKnown.Inbox).Key).OrderBy(i => i.Key).ToList());
        var unread = inbox.Skip(1).First(i => !i.IsRead);
        _stub.Mailbox.SetRead(unread.Key, true);
        _stub.Mailbox.Remove(inbox[0].Key);
        (_, o) = await Get(delta);
        var values = o!["value"]!.AsArray();
        Assert.Equal(2, values.Count);
        Assert.Contains(values, v => v!["@removed"] is not null && (string)v["id"]! == Ids.RestItemId(inbox[0].Key));
        Assert.Contains(values, v => v!["@removed"] is null && (bool)v["isRead"]!);
    }

    [Fact]
    public async System.Threading.Tasks.Task Throttle_returns_429_with_retry_after()
    {
        _stub.Throttle = (n, _) => n == 1 ? 2 : null;
        var r = await _http.GetAsync("me/mailFolders/inbox");
        Assert.Equal((HttpStatusCode)429, r.StatusCode);
        Assert.Equal(TimeSpan.FromSeconds(2), r.Headers.RetryAfter!.Delta);
        r = await _http.GetAsync("me/mailFolders/inbox");
        Assert.Equal(HttpStatusCode.OK, r.StatusCode);
    }

    [Fact]
    public async System.Threading.Tasks.Task Calendar_is_not_a_mail_folder()
    {
        var (_, o) = await Get("me/mailFolders?$top=50");
        Assert.DoesNotContain(o!["value"]!.AsArray(), f => (string)f!["displayName"]! == "Calendar");
        (_, o) = await Get("me/calendarView?startDateTime=2026-12-15T00:00:00Z&endDateTime=2026-12-20T00:00:00Z&$orderby=start/dateTime");
        Assert.Equal(5, o!["value"]!.AsArray().Count);
    }

    [Fact]
    public async System.Threading.Tasks.Task Missing_token_is_401()
    {
        using var anon = new HttpClient();
        var r = await anon.GetAsync(_stub.BaseUrl + "/me/mailFolders/inbox");
        Assert.Equal(HttpStatusCode.Unauthorized, r.StatusCode);
    }
}
