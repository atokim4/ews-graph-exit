using System.Globalization;
using System.Xml.Linq;
using EwsGraph.Mailbox;
using MbFilter = EwsGraph.Mailbox.Filter;

namespace EwsGraph.Stubs.Ews;

internal sealed record Shape(string BaseShape, string? BodyType, IReadOnlySet<string> Additional)
{
    public bool IdOnly => BaseShape == "IdOnly";
    public bool Wants(string fieldUri) => !IdOnly || Additional.Contains(fieldUri);
}

/// <summary>Parses the EWS request elements the stub understands. Anything else fails loudly.</summary>
internal static class EwsReader
{
    public static int FolderKey(Mailbox.Mailbox mb, XElement idElement)
    {
        if (idElement.Name == Ns.T + "DistinguishedFolderId")
            return mb.Read(m => m.RequireWellKnown(FieldUris.Distinguished((string)idElement.Attribute("Id")!)).Key);
        if (idElement.Name == Ns.T + "FolderId")
        {
            var id = (string?)idElement.Attribute("Id") ?? "";
            if (Ids.TryFolderKey(id, out var key)) return mb.Read(m => m.RequireFolder(key).Key);
            throw new EwsFault("ErrorInvalidIdMalformed", "Id is malformed.");
        }
        throw new EwsFault("ErrorInvalidRequest", $"Unexpected folder id element {idElement.Name.LocalName}.");
    }

    public static IEnumerable<int> FolderKeys(Mailbox.Mailbox mb, XElement? container) =>
        container?.Elements().Select(e => FolderKey(mb, e)) ?? throw new EwsFault("ErrorInvalidRequest", "Folder ids missing.");

    public static int ItemKey(XElement itemId)
    {
        var id = (string?)itemId.Attribute("Id") ?? "";
        return Ids.TryItemKey(id, out var key) ? key : throw new EwsFault("ErrorInvalidIdMalformed", "Id is malformed.");
    }

    public static Shape ReadShape(XElement? shape)
    {
        if (shape is null) return new Shape("Default", null, new HashSet<string>());
        var baseShape = (string?)shape.Element(Ns.T + "BaseShape") ?? "Default";
        var bodyType = (string?)shape.Element(Ns.T + "BodyType");
        var add = shape.Element(Ns.T + "AdditionalProperties")?.Elements(Ns.T + "FieldURI")
            .Select(e => (string)e.Attribute("FieldURI")!).ToHashSet() ?? new HashSet<string>();
        return new Shape(baseShape, bodyType, add);
    }

    public static MbFilter? ReadRestriction(XElement? restriction) =>
        restriction is null ? null : ReadFilter(restriction.Elements().Single());

    private static MbFilter ReadFilter(XElement e)
    {
        switch (e.Name.LocalName)
        {
            case "And": return new And(e.Elements().Select(ReadFilter).ToList());
            case "Or": return new Or(e.Elements().Select(ReadFilter).ToList());
            case "Not": return new Not(ReadFilter(e.Elements().Single()));
            case "Exists": return new Exists(FieldUris.Resolve(FieldUriOf(e)));
            case "Contains":
            {
                var mode = (string?)e.Attribute("ContainmentMode") ?? "Substring";
                var cmp = (string?)e.Attribute("ContainmentComparison") ?? "Exact";
                var value = (string)e.Element(Ns.T + "Constant")!.Attribute("Value")!;
                var textMode = mode switch
                {
                    "FullString" => TextMode.FullString,
                    "Prefixed" => TextMode.Prefixed,
                    "Substring" => TextMode.Substring,
                    _ => throw new EwsFault("ErrorUnsupportedQueryFilter", $"ContainmentMode {mode} is not supported by the stub."),
                };
                return new ContainsText(FieldUris.Resolve(FieldUriOf(e)), value, textMode, cmp != "Exact");
            }
            case "IsEqualTo": return Cmp(e, CmpOp.Eq);
            case "IsNotEqualTo": return Cmp(e, CmpOp.Ne);
            case "IsGreaterThan": return Cmp(e, CmpOp.Gt);
            case "IsGreaterThanOrEqualTo": return Cmp(e, CmpOp.Ge);
            case "IsLessThan": return Cmp(e, CmpOp.Lt);
            case "IsLessThanOrEqualTo": return Cmp(e, CmpOp.Le);
            default: throw new EwsFault("ErrorUnsupportedQueryFilter", $"Restriction element {e.Name.LocalName} is not supported by the stub.");
        }
    }

    private static Compare Cmp(XElement e, CmpOp op)
    {
        var prop = FieldUris.Resolve(FieldUriOf(e));
        var raw = (string)e.Element(Ns.T + "FieldURIOrConstant")!.Element(Ns.T + "Constant")!.Attribute("Value")!;
        object value = prop switch
        {
            Prop.Received or Prop.Sent or Prop.Created or Prop.Start or Prop.End =>
                DateTimeOffset.Parse(raw, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal),
            Prop.IsRead or Prop.HasAttachments or Prop.IsDraft => bool.Parse(raw),
            Prop.Size => int.Parse(raw, CultureInfo.InvariantCulture),
            _ => raw,
        };
        return new Compare(prop, op, value);
    }

    private static string FieldUriOf(XElement e) =>
        (string?)e.Element(Ns.T + "FieldURI")?.Attribute("FieldURI")
        ?? throw new EwsFault("ErrorUnsupportedPathForQuery", "Only FieldURI paths are supported by the stub (no ExtendedFieldURI/IndexedFieldURI).");

    public static IReadOnlyList<Sort> ReadSort(XElement? sortOrder) =>
        sortOrder?.Elements(Ns.T + "FieldOrder").Select(fo =>
            new Sort(FieldUris.Resolve(FieldUriOf(fo)), (string?)fo.Attribute("Order") == "Descending")).ToList()
        ?? (IReadOnlyList<Sort>)Array.Empty<Sort>();

    public static DateTimeOffset Date(string s) => DateTimeOffset.Parse(s, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal);

    public static List<MailAddress> Mailboxes(XElement? container) =>
        container?.Elements(Ns.T + "Mailbox").Select(m => new MailAddress(
            (string?)m.Element(Ns.T + "Name") ?? (string?)m.Element(Ns.T + "EmailAddress") ?? "",
            (string?)m.Element(Ns.T + "EmailAddress") ?? throw new EwsFault("ErrorInvalidRecipients", "Recipient without EmailAddress."))).ToList()
        ?? new List<MailAddress>();
}
