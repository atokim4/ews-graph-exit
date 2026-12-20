using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace EwsDoctor;

public sealed record Site(string File, int Line, string Member, string Key, string? Op, string? Graph, SiteStatus Status, string? Note);

/// <summary>
/// Compiles every .cs file of a folder into one Roslyn compilation, with the .NET 8 reference assemblies and the
/// real EWS Managed API 2.2.0 as metadata references, then records each expression that binds to a member of
/// Microsoft.Exchange.WebServices.Data. Unrelated unresolved symbols (other packages) are ignored; only symbols
/// that resolve into the EWS namespace count, so a type merely named "ExchangeService" elsewhere never matches.
/// </summary>
public sealed class Scanner(ShimSurface shim)
{
    private const string EwsNs = "Microsoft.Exchange.WebServices.Data";
    private static readonly Lazy<IReadOnlyList<MetadataReference>> Refs = new(LoadRefs);

    private static IReadOnlyList<MetadataReference> LoadRefs()
    {
        var tpa = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator);
        var refs = tpa.Where(p => Path.GetFileName(p).StartsWith("System", StringComparison.Ordinal) || Path.GetFileName(p) is "mscorlib.dll" or "netstandard.dll")
            .Select(p => (MetadataReference)MetadataReference.CreateFromFile(p)).ToList();
        var ews = Path.Combine(AppContext.BaseDirectory, "ews", "Microsoft.Exchange.WebServices.dll");
        if (!File.Exists(ews)) throw new FileNotFoundException("EWS metadata assembly not found next to ews-doctor.", ews);
        refs.Add(MetadataReference.CreateFromFile(ews));
        return refs;
    }

    public static IEnumerable<string> SourceFiles(string root) =>
        Directory.EnumerateFiles(root, "*.cs", SearchOption.AllDirectories)
            // skip build output and vendored folders below the root (not above it: the root itself may live in bin/)
            .Where(f => !Path.GetRelativePath(root, f).Split(Path.DirectorySeparatorChar).Any(d => d is "bin" or "obj" or "node_modules" or "packages" or ".git"))
            .Where(f => new FileInfo(f).Length < 2_000_000);

    public List<Site> Scan(string root)
    {
        var files = SourceFiles(root).ToList();
        // cheap prefilter: only files that mention the EWS namespace or a well-known EWS type are compiled as "hot"
        var trees = files.Select(f => CSharpSyntaxTree.ParseText(File.ReadAllText(f), new CSharpParseOptions(LanguageVersion.Preview), path: f)).ToList();
        var comp = CSharpCompilation.Create("scan", trees, Refs.Value, new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, allowUnsafe: true));
        var sites = new List<Site>();
        foreach (var tree in trees)
        {
            var text = tree.ToString();
            if (!text.Contains("Exchange.WebServices", StringComparison.Ordinal) && !text.Contains("ExchangeService", StringComparison.Ordinal)) continue;
            var model = comp.GetSemanticModel(tree, ignoreAccessibility: true);
            foreach (var node in tree.GetRoot().DescendantNodes())
            {
                ISymbol? symbol;
                string? receiver = null;
                switch (node)
                {
                    case InvocationExpressionSyntax inv:
                        symbol = model.GetSymbolInfo(inv).Symbol ?? model.GetSymbolInfo(inv).CandidateSymbols.FirstOrDefault();
                        if (inv.Expression is MemberAccessExpressionSyntax target) receiver = model.GetTypeInfo(target.Expression).Type?.Name;
                        break;
                    case BaseObjectCreationExpressionSyntax oc:
                        symbol = model.GetSymbolInfo(oc).Symbol ?? model.GetSymbolInfo(oc).CandidateSymbols.FirstOrDefault();
                        break;
                    case MemberAccessExpressionSyntax ma when ma.Parent is not InvocationExpressionSyntax:
                        symbol = model.GetSymbolInfo(ma).Symbol;
                        receiver = model.GetTypeInfo(ma.Expression).Type?.Name;
                        if (symbol is not (IPropertySymbol or IFieldSymbol)) continue;
                        break;
                    case IdentifierNameSyntax id when id.Parent is AssignmentExpressionSyntax { Parent: InitializerExpressionSyntax }:
                        symbol = model.GetSymbolInfo(id).Symbol; // object initializer: new ItemView(10) { Traversal = ... }
                        if (symbol is not IPropertySymbol) continue;
                        break;
                    default: continue;
                }
                if (symbol is null || !InEws(symbol)) continue;
                sites.Add(Classify(symbol, receiver, tree.FilePath, node.GetLocation().GetLineSpan().StartLinePosition.Line + 1, root));
            }
        }
        return sites;
    }

    private static bool InEws(ISymbol s) => s.ContainingType is { } t && t.ContainingNamespace?.ToDisplayString() == EwsNs;

    private static string TypeName(INamedTypeSymbol t) => t.ContainingType is { } outer ? TypeName(outer) + "." + t.Name : t.Name;

    private Site Classify(ISymbol symbol, string? receiver, string path, int line, string root)
    {
        var type = TypeName(symbol.ContainingType.OriginalDefinition);
        var memberKey = symbol switch
        {
            IMethodSymbol m when m.MethodKind == MethodKind.Constructor => $".ctor({Params(m)})",
            IMethodSymbol m => $"{m.Name}({Params(m)})",
            _ => symbol.Name,
        };
        var key = $"{type}.{memberKey}";
        var shortKey = symbol is IMethodSymbol { MethodKind: MethodKind.Constructor } ? $"{type}..ctor" : $"{type}.{symbol.Name}";
        var op = Catalog.OpFor($"{type}.{symbol.Name}") ?? (symbol is IMethodSymbol { MethodKind: MethodKind.Constructor } ? Catalog.OpFor(type) : null);
        SiteStatus status; string? note = null;
        // connection settings live on ExchangeServiceBase (Credentials, Timeout, UseDefaultCredentials...)
        var setupKey = type == "ExchangeServiceBase" ? "ExchangeService" + shortKey[type.Length..] : shortKey;
        if (Catalog.SetupMembers.Contains(setupKey)) status = SiteStatus.Setup;
        else if (Catalog.Refused.TryGetValue(key, out note) || Catalog.Refused.TryGetValue(shortKey, out note)) status = SiteStatus.Refused;
        else if (!shim.Has(type, memberKey, receiver)) status = SiteStatus.Missing;
        else if (Catalog.Differs.TryGetValue(shortKey, out note)) status = SiteStatus.Differs;
        else status = SiteStatus.Supported;
        if (status == SiteStatus.Setup && shortKey == "WebCredentials..ctor") note = "Graph needs OAuth: replace with GraphCompatOptions.TokenProvider";
        return new Site(Path.GetRelativePath(root, path), line, shortKey, key, op?.Op, op?.Graph, status, note);
    }

    private static string Params(IMethodSymbol m) => string.Join(",", m.OriginalDefinition.Parameters.Select(p => Simple(p.Type)));

    private static string Simple(ITypeSymbol t) => t switch
    {
        IArrayTypeSymbol a => Simple(a.ElementType) + "[]",
        INamedTypeSymbol { IsGenericType: true, ConstructedFrom.SpecialType: SpecialType.System_Nullable_T } n => Simple(n.TypeArguments[0]),
        _ => t.MetadataName is var mn && mn.IndexOf('`') is var i and >= 0 ? mn[..i] : t.MetadataName,
    };
}
