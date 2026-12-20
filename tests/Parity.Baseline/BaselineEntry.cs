using Microsoft.Exchange.WebServices.Data;
using Parity.Scenarios;

namespace Parity.Baseline;

/// <summary>Runs a scenario with the real EWS Managed API against an EWS endpoint (the local EWS stub).</summary>
public static class BaselineEntry
{
    public static IReadOnlyList<string> ScenarioNames => Scenarios.Scenarios.Names;

    public static string Run(string scenario, Uri ewsUrl)
    {
        var service = new ExchangeService(ExchangeVersion.Exchange2013_SP1, TimeZoneInfo.Utc)
        {
            Url = ewsUrl,
            Credentials = new WebCredentials("svc.mailbox@example.com", "stub-only"),
        };
        var t = new Transcript();
        try { Scenarios.Scenarios.Run(scenario, service, t); }
        catch (Exception e) { t.Line("exception", e.GetType().Name, e.Message); }
        return t.ToString();
    }
}
