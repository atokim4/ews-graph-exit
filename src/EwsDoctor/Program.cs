using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using EwsDoctor;

if (args.Length == 0 || args[0] is "-h" or "--help")
{
    Console.WriteLine("""
        ews-doctor <folder> [--json <file>] [--md <file>]

        Finds EWS Managed API (Microsoft.Exchange.WebServices.Data) call sites in C# sources, maps each to its
        Microsoft Graph call and reports how many the EwsGraph.Compat shim covers:
          Supported  compiles against the shim and is covered by parity tests
          Setup      connection/auth lines you change once (Graph needs OAuth)
          Differs    runs, with a documented semantic difference
          Refused    compiles, but the shim throws GraphUnsupportedException (no exact Graph form)
          Missing    not in the shim yet: will not compile after the package swap
        Exit code: 0 = no EWS usage or nothing Missing/Refused, 2 = work needed, 1 = error.
        """);
    return 0;
}

try
{
    var root = Path.GetFullPath(args[0]);
    if (!Directory.Exists(root)) { Console.Error.WriteLine($"Not a folder: {root}"); return 1; }
    string? Opt(string name) => args.SkipWhile(a => a != name).Skip(1).FirstOrDefault();

    var shim = new ShimSurface(typeof(EwsGraph.Compat.GraphCompatOptions).Assembly);
    var sites = new Scanner(shim).Scan(root);
    var report = Report.Build(root, sites);
    var lexical = LexicalScanner.Scan(root);

    if (Opt("--json") is { } json)
        File.WriteAllText(json, JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true, Converters = { new JsonStringEnumConverter() } }));
    if (Opt("--md") is { } md) File.WriteAllText(md, Report.Markdown(report));
    Console.Write(Report.Text(report));
    if (lexical.Count > 0)
    {
        Console.WriteLine($"lexical (not symbol-resolved): {lexical.Count} sites: " + string.Join(", ",
            lexical.GroupBy(l => $"{l.Kind}:{l.Member}").OrderByDescending(g => g.Count()).Take(12).Select(g => $"{g.Key} x{g.Count()}")));
        if (Opt("--json") is { } lj)
            File.WriteAllText(Path.ChangeExtension(lj, ".lexical.json"), JsonSerializer.Serialize(lexical, new JsonSerializerOptions { WriteIndented = true }));
    }
    return (report.Sites.Count == 0 && lexical.Count == 0) || report.Sites.All(s => s.Status is SiteStatus.Supported or SiteStatus.Setup or SiteStatus.Differs) ? 0 : 2;
}
catch (Exception e)
{
    Console.Error.WriteLine("ews-doctor: " + e.Message);
    return 1;
}

namespace EwsDoctor
{
    public sealed record Summary(int Sites, int Supported, int Setup, int Differs, int Refused, int Missing, double CoveragePercent);
    public sealed record ReportData(string Root, Summary Summary, IReadOnlyList<KeyValuePair<string, int>> Ops,
        IReadOnlyList<KeyValuePair<string, int>> TopMissing, IReadOnlyList<Site> Sites);

    public static class Report
    {
        /// <summary>Coverage = sites that work after the swap (Supported + Differs) over sites that are not one-time setup.</summary>
        public static ReportData Build(string root, List<Site> sites)
        {
            int C(SiteStatus s) => sites.Count(x => x.Status == s);
            var work = sites.Count - C(SiteStatus.Setup);
            var cov = work == 0 ? 100.0 : Math.Round(100.0 * (C(SiteStatus.Supported) + C(SiteStatus.Differs)) / work, 1);
            var ops = sites.Where(s => s.Op is not null).GroupBy(s => s.Op!).Select(g => new KeyValuePair<string, int>(g.Key, g.Count()))
                .OrderByDescending(k => k.Value).ThenBy(k => k.Key).ToList();
            var missing = sites.Where(s => s.Status == SiteStatus.Missing).GroupBy(s => s.Key).Select(g => new KeyValuePair<string, int>(g.Key, g.Count()))
                .OrderByDescending(k => k.Value).ThenBy(k => k.Key).ToList();
            return new ReportData(root, new Summary(sites.Count, C(SiteStatus.Supported), C(SiteStatus.Setup), C(SiteStatus.Differs), C(SiteStatus.Refused), C(SiteStatus.Missing), cov),
                ops, missing, sites.OrderBy(s => s.File, StringComparer.Ordinal).ThenBy(s => s.Line).ToList());
        }

        public static string Text(ReportData r)
        {
            var s = r.Summary;
            var sb = new StringBuilder();
            sb.AppendLine($"EWS call sites: {s.Sites}  supported {s.Supported}  setup {s.Setup}  differs {s.Differs}  refused {s.Refused}  missing {s.Missing}");
            sb.AppendLine($"shim coverage (excluding setup lines): {s.CoveragePercent}%");
            if (r.Ops.Count > 0) sb.AppendLine("operations: " + string.Join(", ", r.Ops.Select(o => $"{o.Key} x{o.Value}")));
            foreach (var m in r.TopMissing.Take(10)) sb.AppendLine($"  missing: {m.Key} x{m.Value}");
            foreach (var site in r.Sites.Where(x => x.Status is SiteStatus.Refused or SiteStatus.Differs).Take(20))
                sb.AppendLine($"  {site.Status.ToString().ToLowerInvariant()}: {site.File}:{site.Line} {site.Member} ({site.Note})");
            return sb.ToString();
        }

        public static string Markdown(ReportData r)
        {
            var sb = new StringBuilder();
            sb.AppendLine("# ews-doctor report").AppendLine();
            var s = r.Summary;
            sb.AppendLine($"| sites | supported | setup | differs | refused | missing | coverage |\n|---|---|---|---|---|---|---|\n| {s.Sites} | {s.Supported} | {s.Setup} | {s.Differs} | {s.Refused} | {s.Missing} | {s.CoveragePercent}% |").AppendLine();
            sb.AppendLine("| file:line | EWS member | Graph | status | note |\n|---|---|---|---|---|");
            foreach (var x in r.Sites)
                sb.AppendLine($"| {x.File}:{x.Line} | `{x.Member}` | {x.Graph ?? ""} | {x.Status} | {x.Note ?? ""} |");
            return sb.ToString();
        }
    }
}
