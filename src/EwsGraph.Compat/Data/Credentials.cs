namespace Microsoft.Exchange.WebServices.Data;

public abstract class ExchangeCredentials { }

/// <summary>Kept so call sites compile. Graph has no username/password auth; the shim refuses it at the first call.</summary>
public sealed class WebCredentials : ExchangeCredentials
{
    public WebCredentials() { }
    public WebCredentials(string username, string password) { Username = username; }
    public WebCredentials(string username, string password, string domain) { Username = username; }
    public string? Username { get; }
}

/// <summary>
/// Bearer token credentials. A token issued for EWS (audience outlook.office365.com) is NOT valid for Graph; the shim
/// takes Graph tokens from <c>GraphCompatOptions.TokenProvider</c>, and uses this token only if no provider is set.
/// </summary>
public sealed class OAuthCredentials : ExchangeCredentials
{
    public OAuthCredentials(string token) { Token = token.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase) ? token[7..] : token; }
    public string Token { get; }
}
