using System.Text.RegularExpressions;

namespace EwsDoctor;

public sealed record LexicalSite(string File, int Line, string Kind, string Member);

/// <summary>
/// Token-level detection for code Roslyn can't bind: Node/TypeScript files that import ews-javascript-api, and C#
/// that posts raw SOAP to Exchange.asmx. Results are labelled lexical: they count call-shaped text, not resolved
/// symbols, and are reported separately from the semantic C# numbers.
/// </summary>
public static partial class LexicalScanner
{
    private static readonly string[] JsExt = { ".js", ".mjs", ".cjs", ".ts", ".mts", ".cts" };

    [GeneratedRegex(@"(require\(\s*['""]ews-javascript-api['""]\s*\)|from\s+['""]ews-javascript-api['""])")]
    private static partial Regex JsImport();

    [GeneratedRegex(@"\.(FindItems|FindFolders|FindAppointments|SyncFolderItems|SyncFolderHierarchy|BindToItems|LoadPropertiesForItems|Bind|Load|SendAndSaveCopy|Send|Save|Update|Delete|Move|Copy|ResolveName|GetUserAvailability|SubscribeToStreamingNotifications|SubscribeToPullNotifications|AutodiscoverUrl|ConvertId|GetAttachments|Reply|Forward)\s*\(")]
    private static partial Regex JsCall();

    [GeneratedRegex(@"new\s+(?:ews\.)?(ExchangeService|EmailMessage|Appointment|ItemView|FolderView|CalendarView|WebCredentials|OAuthCredentials|StreamingSubscriptionConnection|ExtendedPropertyDefinition)\s*\(")]
    private static partial Regex JsNew();

    [GeneratedRegex(@"Exchange\.asmx|schemas\.microsoft\.com/exchange/services/2006/(messages|types)", RegexOptions.IgnoreCase)]
    private static partial Regex RawSoap();

    [GeneratedRegex(@"<(?:m:|mes:|messages:)?(FindItem|GetItem|CreateItem|SendItem|UpdateItem|DeleteItem|MoveItem|FindFolder|GetFolder|SyncFolderItems|GetAttachment|CreateAttachment|ResolveNames|Subscribe|GetStreamingEvents)\b")]
    private static partial Regex SoapOp();

    public static List<LexicalSite> Scan(string root)
    {
        var sites = new List<LexicalSite>();
        foreach (var f in Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(root, f);
            if (rel.Split(Path.DirectorySeparatorChar).Any(d => d is "bin" or "obj" or "node_modules" or ".git" or "dist" or "vendor")) continue;
            if (new FileInfo(f).Length > 1_000_000) continue;
            var ext = Path.GetExtension(f).ToLowerInvariant();
            if (JsExt.Contains(ext))
            {
                var text = File.ReadAllText(f);
                if (!JsImport().IsMatch(text)) continue;
                var lines = text.Split('\n');
                for (var i = 0; i < lines.Length; i++)
                {
                    foreach (Match m in JsNew().Matches(lines[i])) sites.Add(new(rel, i + 1, "node", "new " + m.Groups[1].Value));
                    foreach (Match m in JsCall().Matches(lines[i])) sites.Add(new(rel, i + 1, "node", m.Groups[1].Value));
                }
            }
            else if (ext is ".cs" or ".vb")
            {
                var text = File.ReadAllText(f);
                if (text.Contains("Microsoft.Exchange.WebServices", StringComparison.Ordinal) || !RawSoap().IsMatch(text)) continue;
                var lines = text.Split('\n');
                for (var i = 0; i < lines.Length; i++)
                    foreach (Match m in SoapOp().Matches(lines[i])) sites.Add(new(rel, i + 1, "raw-soap", m.Groups[1].Value));
            }
        }
        return sites;
    }
}
