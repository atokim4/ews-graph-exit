using EwsGraph.Mailbox;
using EwsGraph.Stubs.Ews;
using Parity.Baseline;
using Xunit.Abstractions;

namespace EwsGraph.Tests;

public class BaselineProbe(ITestOutputHelper output)
{
    public static IEnumerable<object[]> Names => BaselineEntry.ScenarioNames.Select(n => new object[] { n });

    [Theory]
    [MemberData(nameof(Names))]
    public async System.Threading.Tasks.Task Real_ews_client_runs_scenario_against_ews_stub(string scenario)
    {
        await using var stub = await EwsStubServer.StartAsync(Seed.Create());
        var transcript = await System.Threading.Tasks.Task.Run(() => BaselineEntry.Run(scenario, stub.Url));
        output.WriteLine(transcript);
        output.WriteLine("calls: " + string.Join(",", stub.Calls));
        Assert.DoesNotContain("exception:", transcript);
    }
}
