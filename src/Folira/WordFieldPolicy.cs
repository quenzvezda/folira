using System.Text;
using System.Xml.Linq;

namespace Folira;

// Native Word rendering accepts fields that only reference content inside the
// document (page numbers, tables of contents, captions, cross-references and
// document properties). Word shows their stored results: field updates on print
// are disabled. Every complex field's instruction is assembled across runs before
// its name is checked, so a split INCLUDETEXT or DDEAUTO instruction is still seen.
public static class WordFieldPolicy
{
    public const string Supported = "PAGE, NUMPAGES, SECTIONPAGES, SECTION, TOC, TC, XE, SEQ, REF, PAGEREF, NOTEREF, STYLEREF, DOCPROPERTY and internal HYPERLINK \\l";
    static readonly HashSet<string> Allowed = new(StringComparer.OrdinalIgnoreCase)
    {
        "PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION", "TOC", "TC", "XE", "SEQ", "REF", "PAGEREF", "NOTEREF", "STYLEREF", "DOCPROPERTY", "HYPERLINK",
    };

    sealed class Field { public readonly StringBuilder Instruction = new(); public bool Separated; }

    // Returns null when every field in the part is supported, otherwise the reason.
    public static string? Refusal(XDocument xml)
    {
        var w = ReadingPackage.W;
        var open = new Stack<Field>();
        foreach (var e in xml.Descendants())
        {
            if (e.Name == w + "fldSimple")
            {
                if (Unsupported((string?)e.Attribute(w + "instr") ?? "") is { } simple) return simple;
            }
            else if (e.Name == w + "fldChar")
            {
                if (e.Element(w + "fldData") is not null) return "a field with binary field data";
                switch ((string?)e.Attribute(w + "fldCharType"))
                {
                    case "begin":
                        // A field nested inside an instruction computes part of that instruction.
                        if (open.TryPeek(out var outer) && !outer.Separated) return "a field nested inside another field's instruction";
                        open.Push(new Field());
                        break;
                    case "separate":
                        if (!open.TryPeek(out var current) || current.Separated) return "an unbalanced field";
                        if (Unsupported(current.Instruction.ToString()) is { } separated) return separated;
                        current.Separated = true;
                        break;
                    case "end":
                        if (!open.TryPop(out var ended)) return "an unbalanced field";
                        if (!ended.Separated && Unsupported(ended.Instruction.ToString()) is { } closed) return closed;
                        break;
                    default:
                        return "a field with an unknown field character";
                }
            }
            else if (e.Name == w + "instrText" || e.Name == w + "delInstrText")
            {
                if (!open.TryPeek(out var current) || current.Separated) return "field instruction text outside a field instruction";
                current.Instruction.Append(e.Value);
            }
        }
        return open.Count == 0 ? null : "an unbalanced field";
    }

    static string? Unsupported(string instruction)
    {
        var tokens = Tokens(instruction);
        if (tokens.Count == 0) return "an empty field instruction";
        string name = tokens[0];
        if (!Allowed.Contains(name)) return "a " + (name.Length > 32 ? name[..32] : name).ToUpperInvariant() + " field";
        // Only the in-document form: HYPERLINK \l "bookmark", with no file or web target.
        if (name.Equals("HYPERLINK", StringComparison.OrdinalIgnoreCase) && (tokens.Count < 2 || !tokens[1].Equals("\\l", StringComparison.OrdinalIgnoreCase)))
            return "a HYPERLINK field with a file or web target";
        return null;
    }

    static List<string> Tokens(string instruction)
    {
        var tokens = new List<string>();
        var token = new StringBuilder();
        bool quoted = false, any = false;
        foreach (char c in instruction)
        {
            if (c == '"') { quoted = !quoted; any = true; continue; }
            if (!quoted && char.IsWhiteSpace(c))
            {
                if (any) { tokens.Add(token.ToString()); token.Clear(); any = false; }
                continue;
            }
            token.Append(c); any = true;
        }
        if (any) tokens.Add(token.ToString());
        return tokens;
    }
}
