using EwsGraph.Compat;
using Microsoft.Exchange.WebServices.Data;
using Parity.Scenarios;

namespace Parity.Shim;

public sealed record ShimRun(string Transcript, int Requests, int Throttled, int IdTranslations);

/// <summary>Runs a scenario through the shim. Only the connection lines differ from the baseline entry.</summary>
public static class ShimEntry
{
    public static ShimRun Run(string scenario, Uri graphBaseUrl, string token, int maxRetries = 3)
    {
        var service = new ExchangeService(ExchangeVersion.Exchange2013_SP1, TimeZoneInfo.Utc)
        {
            Url = new Uri("https://outlook.office365.com/EWS/Exchange.asmx"),
        };
        service.UseMicrosoftGraph(new GraphCompatOptions
        {
            BaseUrl = graphBaseUrl,
            TokenProvider = _ => Task.FromResult(token),
            Mailbox = "svc.mailbox@example.com",
            MaxRetries = maxRetries,
        });
        var t = new Transcript();
        try { Scenarios.Scenarios.Run(scenario, service, t); }
        catch (Exception e) { t.Line("exception", e.GetType().Name, e.Message); }
        var (req, thr, ids) = service.GraphStats();
        return new ShimRun(t.ToString(), req, thr, ids);
    }
}
