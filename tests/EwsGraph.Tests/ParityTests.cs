using EwsGraph.Mailbox;
using EwsGraph.Stubs.Ews;
using EwsGraph.Stubs.Graph;
using Parity.Baseline;
using Parity.Shim;
using Xunit.Abstractions;

namespace EwsGraph.Tests;

/// <summary>
/// The parity measurement: each scenario runs (a) with the real EWS Managed API 2.2.0 against the EWS stub and
/// (b) through the shim against the Graph stub, both on a fresh copy of the same seeded mailbox. Transcripts must
/// match line for line, except scenarios listed in <see cref="ExpectedDifferences"/>, whose shim transcript must
/// show the documented explicit refusal or the documented semantic difference.
/// </summary>
public class ParityTests(ITestOutputHelper output)
{
    public static IEnumerable<object[]> Names => BaselineEntry.ScenarioNames.Select(n => new object[] { n });

    /// <summary>scenario -> substring the shim transcript must contain instead of matching the baseline.</summary>
    internal static readonly Dictionary<string, string> ExpectedDifferences = new()
    {
        ["contains_case_sensitive"] = "GraphUnsupportedException | Not supported on Microsoft Graph: ContainsSubstring:ComparisonMode.Exact",
        // Graph mailFolders lists mail folders only; EWS FindFolders under MsgFolderRoot also returns Calendar.
        ["find_folders_deep"] = "folders: 7",
        // Graph delta has no read-flag-only change type: the flip arrives as an Update carrying the item.
        ["sync_folder_items"] = "change: Update | AAMk++++/z4AAAAhAAAAAP8= | null",
    };

    internal static async Task<(string Baseline, ShimRun Shim)> RunBoth(string scenario)
    {
        await using var ews = await EwsStubServer.StartAsync(Seed.Create());
        await using var graph = await GraphStubServer.StartAsync(Seed.Create());
        var baseline = await Task.Run(() => BaselineEntry.Run(scenario, ews.Url));
        var shim = await Task.Run(() => ShimEntry.Run(scenario, graph.BaseUrl, GraphStubServer.Token));
        return (baseline, shim);
    }

    [Theory]
    [MemberData(nameof(Names))]
    public async Task Shim_on_graph_matches_real_ews_client(string scenario)
    {
        var (baseline, shim) = await RunBoth(scenario);
        output.WriteLine("--- baseline (EWS Managed API 2.2.0 -> EWS stub)\n" + baseline);
        output.WriteLine($"--- shim (EwsGraph.Compat -> Graph stub) requests={shim.Requests} idTranslations={shim.IdTranslations}\n" + shim.Transcript);
        Assert.DoesNotContain("exception:", baseline);
        if (ExpectedDifferences.TryGetValue(scenario, out var expected)) Assert.Contains(expected, shim.Transcript);
        else Assert.Equal(baseline, shim.Transcript);
    }

    [Fact]
    public async Task Throttled_graph_still_matches_baseline_and_waits_retry_after()
    {
        await using var ews = await EwsStubServer.StartAsync(Seed.Create());
        await using var graph = await GraphStubServer.StartAsync(Seed.Create());
        graph.Throttle = (n, _) => n % 3 == 0 ? 1 : null; // every third request: 429, Retry-After: 1
        var baseline = await Task.Run(() => BaselineEntry.Run("find_inbox_paged", ews.Url));
        var sw = System.Diagnostics.Stopwatch.StartNew();
        var shim = await Task.Run(() => ShimEntry.Run("find_inbox_paged", graph.BaseUrl, GraphStubServer.Token));
        sw.Stop();
        output.WriteLine($"requests={shim.Requests} throttled={shim.Throttled} elapsed={sw.ElapsedMilliseconds}ms");
        Assert.Equal(baseline, shim.Transcript);
        Assert.True(shim.Throttled >= 2, "expected at least two 429s");
        Assert.True(sw.Elapsed >= TimeSpan.FromSeconds(shim.Throttled * 0.95), "retries must wait Retry-After");
    }

    [Fact]
    public async Task Persistent_throttling_surfaces_as_ErrorServerBusy()
    {
        await using var graph = await GraphStubServer.StartAsync(Seed.Create());
        graph.Throttle = (_, _) => 1;
        var shim = await Task.Run(() => ShimEntry.Run("find_inbox_paged", graph.BaseUrl, GraphStubServer.Token, maxRetries: 1));
        Assert.Contains("exception:", shim.Transcript);
        Assert.Equal(2, shim.Requests); // first try + one retry
    }
}
