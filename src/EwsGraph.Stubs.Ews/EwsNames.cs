using System.Xml.Linq;
using EwsGraph.Mailbox;

namespace EwsGraph.Stubs.Ews;

internal static class Ns
{
    public static readonly XNamespace Soap = "http://schemas.xmlsoap.org/soap/envelope/";
    public static readonly XNamespace M = "http://schemas.microsoft.com/exchange/services/2006/messages";
    public static readonly XNamespace T = "http://schemas.microsoft.com/exchange/services/2006/types";
}

internal static class FieldUris
{
    private static readonly Dictionary<string, Prop> Map = new(StringComparer.Ordinal)
    {
        ["item:Subject"] = Prop.Subject,
        ["item:DateTimeReceived"] = Prop.Received,
        ["item:DateTimeSent"] = Prop.Sent,
        ["item:DateTimeCreated"] = Prop.Created,
        ["item:Importance"] = Prop.Importance,
        ["item:HasAttachments"] = Prop.HasAttachments,
        ["item:Categories"] = Prop.Categories,
        ["item:ItemClass"] = Prop.ItemClass,
        ["item:Size"] = Prop.Size,
        ["message:IsRead"] = Prop.IsRead,
        ["message:InternetMessageId"] = Prop.InternetMessageId,
        ["item:IsDraft"] = Prop.IsDraft,
        ["calendar:Start"] = Prop.Start,
        ["calendar:End"] = Prop.End,
        ["calendar:Location"] = Prop.Location,
    };

    public static Prop Resolve(string fieldUri) =>
        Map.TryGetValue(fieldUri, out var p) ? p
        : throw new EwsFault("ErrorUnsupportedPathForQuery", $"The stub does not support restricting or sorting on '{fieldUri}'.");

    public static WellKnown Distinguished(string id) => id.ToLowerInvariant() switch
    {
        "inbox" => WellKnown.Inbox,
        "sentitems" => WellKnown.SentItems,
        "drafts" => WellKnown.Drafts,
        "deleteditems" => WellKnown.DeletedItems,
        "calendar" => WellKnown.Calendar,
        "msgfolderroot" => WellKnown.MsgFolderRoot,
        _ => throw new EwsFault("ErrorFolderNotFound", $"Distinguished folder '{id}' is not provided by the stub."),
    };
}

internal sealed class EwsFault(string code, string message) : Exception(message)
{
    public string Code { get; } = code;
}
