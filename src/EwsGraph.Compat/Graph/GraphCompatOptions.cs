namespace EwsGraph.Compat;

/// <summary>How the shim reaches Microsoft Graph. Only this object is new in your code; EWS call sites stay as they are.</summary>
public sealed class GraphCompatOptions
{
    /// <summary>Graph root, e.g. https://graph.microsoft.com/v1.0 (national clouds: graph.microsoft.us etc.).</summary>
    public Uri BaseUrl { get; set; } = new("https://graph.microsoft.com/v1.0");

    /// <summary>Returns a Graph access token (audience https://graph.microsoft.com). Typically MSAL AcquireTokenForClient
    /// with scope https://graph.microsoft.com/.default and Mail.ReadWrite / Mail.Send / Calendars.Read application permissions.</summary>
    public Func<CancellationToken, Task<string>>? TokenProvider { get; set; }

    /// <summary>Mailbox to act on (UPN or object id). If null: ImpersonatedUserId, then the AutodiscoverUrl address, then /me.</summary>
    public string? Mailbox { get; set; }

    /// <summary>Retries on 429/503/504 honouring Retry-After (handled by the Graph SDK RetryHandler). Max 10.</summary>
    public int MaxRetries { get; set; } = 3;

    /// <summary>Upper bound for a single Retry-After wait the shim accepts (seconds).</summary>
    public int MaxRetryAfterSeconds { get; set; } = 180;

    /// <summary>For tests: replaces the network handler at the bottom of the SDK pipeline.</summary>
    public HttpMessageHandler? InnerHandler { get; set; }

    /// <summary>Receives one line per Graph request (method, path, status, ms). Off by default.</summary>
    public Action<string>? Trace { get; set; }
}
