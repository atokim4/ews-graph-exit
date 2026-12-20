using System.Globalization;
using EwsGraph.Mailbox;
using MbFilter = EwsGraph.Mailbox.Filter;

namespace EwsGraph.Stubs.Graph;

public sealed class GraphError(int status, string code, string message) : Exception(message)
{
    public int Status { get; } = status;
    public string Code { get; } = code;
}

/// <summary>
/// Recursive-descent parser for the $filter subset Graph supports on messages: eq ne gt ge lt le, and/or/not,
/// parentheses, contains() and startswith(). Unknown properties or functions return 400 like Graph does.
/// </summary>
public sealed class ODataFilter
{
    private static readonly Dictionary<string, Prop> Props = new(StringComparer.OrdinalIgnoreCase)
    {
        ["subject"] = Prop.Subject, ["receivedDateTime"] = Prop.Received, ["sentDateTime"] = Prop.Sent,
        ["createdDateTime"] = Prop.Created, ["isRead"] = Prop.IsRead, ["importance"] = Prop.Importance,
        ["hasAttachments"] = Prop.HasAttachments, ["from/emailAddress/address"] = Prop.FromAddress,
        ["internetMessageId"] = Prop.InternetMessageId, ["isDraft"] = Prop.IsDraft,
        ["start/dateTime"] = Prop.Start, ["end/dateTime"] = Prop.End,
    };

    public static bool TryProp(string path, out Prop p) => Props.TryGetValue(path, out p);

    private readonly List<string> _tokens;
    private int _pos;

    private ODataFilter(string text) { _tokens = Tokenize(text); }

    /// <summary>Parses the filter and returns the properties in the order they first appear (needed for the $orderby rule).</summary>
    public static (MbFilter Filter, IReadOnlyList<Prop> PropsInOrder) Parse(string text)
    {
        var p = new ODataFilter(text);
        var f = p.ParseOr();
        if (p._pos != p._tokens.Count) throw Bad($"Syntax error at '{p._tokens[p._pos]}'.");
        return (f, p._seen);
    }

    private readonly List<Prop> _seen = new();

    private static GraphError Bad(string msg) => new(400, "BadRequest", "Invalid filter clause: " + msg);

    private string? Peek => _pos < _tokens.Count ? _tokens[_pos] : null;
    private string Next() => _pos < _tokens.Count ? _tokens[_pos++] : throw Bad("unexpected end of expression.");
    private void Expect(string t) { if (Next() != t) throw Bad($"expected '{t}'."); }

    private MbFilter ParseOr()
    {
        var items = new List<MbFilter> { ParseAnd() };
        while (string.Equals(Peek, "or", StringComparison.OrdinalIgnoreCase)) { _pos++; items.Add(ParseAnd()); }
        return items.Count == 1 ? items[0] : new Or(items);
    }

    private MbFilter ParseAnd()
    {
        var items = new List<MbFilter> { ParseUnary() };
        while (string.Equals(Peek, "and", StringComparison.OrdinalIgnoreCase)) { _pos++; items.Add(ParseUnary()); }
        return items.Count == 1 ? items[0] : new And(items);
    }

    private MbFilter ParseUnary()
    {
        if (string.Equals(Peek, "not", StringComparison.OrdinalIgnoreCase)) { _pos++; return new Not(ParseUnary()); }
        if (Peek == "(") { _pos++; var f = ParseOr(); Expect(")"); return f; }
        var head = Next();
        if (Peek == "(")
        {
            _pos++;
            var prop = ResolveProp(Next());
            Expect(",");
            var lit = Next();
            Expect(")");
            if (!lit.StartsWith('\'')) throw Bad($"{head} expects a string literal.");
            var value = Unquote(lit);
            return head.ToLowerInvariant() switch
            {
                "contains" => new ContainsText(prop, value, TextMode.Substring, IgnoreCase: true),
                "startswith" => new ContainsText(prop, value, TextMode.Prefixed, IgnoreCase: true),
                _ => throw Bad($"function '{head}' is not supported."),
            };
        }
        var p = ResolveProp(head);
        var op = Next().ToLowerInvariant() switch
        {
            "eq" => CmpOp.Eq, "ne" => CmpOp.Ne, "gt" => CmpOp.Gt, "ge" => CmpOp.Ge, "lt" => CmpOp.Lt, "le" => CmpOp.Le,
            var o => throw Bad($"operator '{o}' is not supported."),
        };
        return new Compare(p, op, Literal(p, Next()));
    }

    private Prop ResolveProp(string path)
    {
        if (!Props.TryGetValue(path, out var p)) throw Bad($"Could not find a property named '{path}' on type 'microsoft.graph.message'.");
        if (!_seen.Contains(p)) _seen.Add(p);
        return p;
    }

    private static object Literal(Prop p, string tok)
    {
        if (tok.StartsWith('\''))
        {
            var s = Unquote(tok);
            // Graph enums are lowercase on the wire; the mailbox stores EWS spelling
            return p == EwsGraph.Mailbox.Prop.Importance ? char.ToUpperInvariant(s[0]) + s[1..].ToLowerInvariant() : s;
        }
        if (tok is "true" or "false") return tok == "true";
        if (DateTimeOffset.TryParse(tok, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var d) && tok.Contains('T')) return d;
        if (int.TryParse(tok, NumberStyles.Integer, CultureInfo.InvariantCulture, out var n)) return n;
        throw Bad($"literal '{tok}' is not valid.");
    }

    private static string Unquote(string tok) => tok[1..^1].Replace("''", "'");

    private static List<string> Tokenize(string s)
    {
        var list = new List<string>();
        var i = 0;
        while (i < s.Length)
        {
            var c = s[i];
            if (char.IsWhiteSpace(c)) { i++; continue; }
            if (c is '(' or ')' or ',') { list.Add(c.ToString()); i++; continue; }
            if (c == '\'')
            {
                var j = i + 1;
                while (true)
                {
                    if (j >= s.Length) throw Bad("unterminated string literal.");
                    if (s[j] == '\'') { if (j + 1 < s.Length && s[j + 1] == '\'') { j += 2; continue; } break; }
                    j++;
                }
                list.Add(s[i..(j + 1)]); i = j + 1; continue;
            }
            var k = i;
            while (k < s.Length && !char.IsWhiteSpace(s[k]) && s[k] is not '(' and not ')' and not ',') k++;
            list.Add(s[i..k]); i = k;
        }
        return list;
    }
}
