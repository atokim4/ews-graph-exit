using Microsoft.Exchange.WebServices.Data;

namespace EwsGraph.Compat;

public static class ExchangeServiceGraphExtensions
{
    /// <summary>Routes this ExchangeService through Microsoft Graph. The only line your code has to add.</summary>
    public static ExchangeService UseMicrosoftGraph(this ExchangeService service, GraphCompatOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        service.Configure(options);
        return service;
    }

    /// <summary>Request counters of the underlying Graph client (requests incl. retries, 429s, translateExchangeIds calls).</summary>
    public static (int Requests, int Throttled, int IdTranslations) GraphStats(this ExchangeService service) =>
        (service.Gateway.RequestCount, service.Gateway.ThrottledCount, service.Gateway.TranslateCalls);
}
