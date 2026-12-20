using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace Parity.Scenarios;

/// <summary>Normalised, line-based record of what a call site observed. Compared verbatim between runs.</summary>
internal sealed class Transcript
{
    private readonly StringBuilder _sb = new();

    public void Line(string label, params object?[] values) =>
        _sb.Append(label).Append(": ").AppendJoin(" | ", values.Select(Format)).Append('\n');

    public static string Format(object? v) => v switch
    {
        null => "null",
        DateTime d => d.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture),
        bool b => b ? "true" : "false",
        byte[] bytes => $"{bytes.Length}B sha256:{Convert.ToHexString(SHA256.HashData(bytes))[..12]}",
        string s => s.Replace("\r", "\\r").Replace("\n", "\\n"),
        IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
        _ => v.ToString() ?? "",
    };

    public override string ToString() => _sb.ToString();
}
