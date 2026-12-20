using System.Reflection;

namespace EwsDoctor;

/// <summary>
/// Public surface of EwsGraph.Compat read by reflection, in the same key format the scanner produces for EWS
/// symbols: "Type.Member(ParamType,...)" for methods/ctors, "Type.Member" for properties, fields and enum members.
/// Coverage is therefore measured against what the shim really exposes, not a hand-kept list.
/// </summary>
public sealed class ShimSurface
{
    private readonly HashSet<string> _keys = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Type> _types = new(StringComparer.Ordinal);

    public ShimSurface(Assembly shim)
    {
        foreach (var t in shim.GetExportedTypes().Where(t => t.Namespace == "Microsoft.Exchange.WebServices.Data"))
        {
            var tn = TypeName(t);
            _types[tn] = t;
            const BindingFlags F = BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;
            foreach (var c in t.GetConstructors()) _keys.Add($"{tn}..ctor({Params(c)})");
            foreach (var m in t.GetMethods(F).Where(m => !m.IsSpecialName)) _keys.Add($"{tn}.{m.Name}({Params(m)})");
            foreach (var p in t.GetProperties(F)) _keys.Add($"{tn}.{p.Name}");
            foreach (var f in t.GetFields(F)) _keys.Add($"{tn}.{f.Name}");
        }
    }

    public int Count => _keys.Count;

    internal static string TypeName(Type t)
    {
        var n = t.IsNested ? TypeName(t.DeclaringType!) + "." + t.Name : t.Name;
        var tick = n.IndexOf('`');
        return tick < 0 ? n : n[..tick];
    }

    private static string Params(MethodBase m) => string.Join(",", m.GetParameters().Select(p => SimpleName(p.ParameterType)));

    internal static string SimpleName(Type t)
    {
        if (t.IsByRef) t = t.GetElementType()!;
        if (Nullable.GetUnderlyingType(t) is { } u) return SimpleName(u);
        if (t.IsArray) return SimpleName(t.GetElementType()!) + "[]";
        var n = t.Name; var tick = n.IndexOf('`');
        return tick < 0 ? n : n[..tick];
    }

    /// <summary>
    /// True if the key exists on the type or, for instance members, on a base type in the shim (EWS and the shim
    /// may declare an inherited member at different levels of the hierarchy).
    /// </summary>
    public bool Has(string typeName, string memberKey, string? receiverTypeName)
    {
        foreach (var start in new[] { typeName, receiverTypeName }.Where(x => x is not null).Distinct())
        {
            if (_keys.Contains($"{start}.{memberKey}")) return true;
            if (!_types.TryGetValue(start!, out var t)) continue;
            for (var b = t.BaseType; b is not null; b = b.BaseType)
                if (_keys.Contains($"{TypeName(b)}.{memberKey}")) return true;
            // a member declared on a base in EWS may be declared on derived types in the shim
            foreach (var d in _types.Values.Where(x => x.IsSubclassOf(t)))
                if (_keys.Contains($"{TypeName(d)}.{memberKey}")) return true;
        }
        return false;
    }
}
