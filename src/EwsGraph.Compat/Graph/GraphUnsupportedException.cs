using Microsoft.Exchange.WebServices.Data;

namespace EwsGraph.Compat;

/// <summary>
/// Thrown when an EWS call cannot be reproduced on Microsoft Graph without changing its results (for example a
/// case-sensitive substring filter, since Graph's contains() ignores case). Derives from ServiceLocalException so
/// existing catch blocks see it; the message names the construct and the closest safe alternative.
/// </summary>
public sealed class GraphUnsupportedException : ServiceLocalException
{
    public GraphUnsupportedException(string construct, string reason) : base($"Not supported on Microsoft Graph: {construct}. {reason}")
    { Construct = construct; }

    /// <summary>Short id of the unsupported construct (stable; used by ews-doctor and in tests).</summary>
    public string Construct { get; }
}
