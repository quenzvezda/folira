using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

// Derives the formula of a shared-formula follower from its master the way Excel does:
// relative row/column parts of A1 cell references move by the follower's offset from
// the master, $-anchored parts stay. Only a deliberately small grammar is handled.
// Anything outside it (whole rows/columns, 3D/external/structured references, unknown
// tokens) is declined, because a wrong derived formula is worse than no formula.
internal static class SharedFormulaTranslator
{
    internal readonly record struct Result(string? Formula, string? Declined);

    static readonly string[] errorLiterals =
    [
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
        "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!"
    ];
    static readonly Regex cellReference = new(@"^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})$", RegexOptions.CultureInvariant);
    // Three letters plus digits outside the grid: neither a certain cell nor a certain name.
    static readonly Regex cellLike = new(@"^\$?[A-Za-z]{1,3}\$?[0-9]+$", RegexOptions.CultureInvariant);

    enum Token { None, Reference, Other }

    static Result Decline(string reason) => new(null, reason);

    static bool IdentifierStart(char ch) => char.IsLetter(ch) || ch is '_' or '\\' or '$';

    static bool IdentifierPart(char ch) => char.IsLetterOrDigit(ch) || ch is '_' or '\\' or '$' or '.' or '?';

    internal static Result Translate(string formula, int rowOffset, int columnOffset)
    {
        var output = new StringBuilder(formula.Length + 16);
        var last = Token.None;
        bool expectRangeEnd = false, afterSheet = false;
        int i = 0;
        while (i < formula.Length)
        {
            char ch = formula[i];
            if (ch == '"')
            {
                if (expectRangeEnd || afterSheet)
                    return Decline("string literal inside a reference");
                int end = QuotedEnd(formula, i, '"');
                if (end < 0)
                    return Decline("unterminated string literal");
                output.Append(formula, i, end - i + 1);
                i = end + 1;
                last = Token.Other;
                continue;
            }
            if (ch == '\'')
            {
                if (expectRangeEnd || afterSheet)
                    return Decline("quoted name inside a reference");
                int end = QuotedEnd(formula, i, '\'');
                if (end < 0 || end + 1 >= formula.Length || formula[end + 1] != '!')
                    return Decline("quoted text that is not a sheet prefix");
                string name = formula.Substring(i + 1, end - i - 1);
                if (name.Contains('[') || name.Contains(':'))
                    return Decline("external or 3D sheet reference");
                output.Append(formula, i, end - i + 2);
                i = end + 2;
                afterSheet = true;
                continue;
            }
            if (ch == '#')
            {
                string? error = errorLiterals.FirstOrDefault(e => string.Compare(formula, i, e, 0, e.Length, StringComparison.OrdinalIgnoreCase) == 0);
                if (error is null || expectRangeEnd || afterSheet && error != "#REF!")
                    return Decline("unrecognized # token");
                output.Append(formula, i, error.Length);
                i += error.Length;
                afterSheet = false;
                last = Token.Other;
                continue;
            }
            if (ch == '{')
            {
                if (expectRangeEnd || afterSheet)
                    return Decline("array constant inside a reference");
                int end = ArrayEnd(formula, i);
                if (end < 0)
                    return Decline("unsupported array constant");
                output.Append(formula, i, end - i + 1);
                i = end + 1;
                last = Token.Other;
                continue;
            }
            if (char.IsAsciiDigit(ch) || ch == '.' && i + 1 < formula.Length && char.IsAsciiDigit(formula[i + 1]))
            {
                if (expectRangeEnd || afterSheet)
                    return Decline("row-only or numeric range reference");
                int end = NumberEnd(formula, i);
                if (end < formula.Length && (IdentifierPart(formula[end]) || formula[end] == ':'))
                    return Decline("row-only range or malformed number");
                output.Append(formula, i, end - i);
                i = end;
                last = Token.Other;
                continue;
            }
            if (IdentifierStart(ch))
            {
                int end = i + 1;
                while (end < formula.Length && IdentifierPart(formula[end]))
                    end++;
                string token = formula[i..end];
                char next = end < formula.Length ? formula[end] : '\0';
                if (next == '(')
                {
                    if (expectRangeEnd || afterSheet || token.Contains('$'))
                        return Decline("function call inside a reference");
                    output.Append(token);
                    i = end;
                    last = Token.Other;
                    continue;
                }
                if (next == '!')
                {
                    if (expectRangeEnd || afterSheet || token.Contains('$'))
                        return Decline("unsupported sheet prefix");
                    output.Append(token).Append('!');
                    i = end + 1;
                    afterSheet = true;
                    continue;
                }
                var match = cellReference.Match(token);
                if (match.Success)
                {
                    int column = ColumnNumber(match.Groups[2].Value), row = int.Parse(match.Groups[4].Value, CultureInfo.InvariantCulture);
                    if (column > 16384 || row is < 1 or > 1048576)
                        return Decline("cell-like token outside worksheet bounds");
                    bool columnAbsolute = match.Groups[1].Length > 0, rowAbsolute = match.Groups[3].Length > 0;
                    if (!columnAbsolute)
                        column += columnOffset;
                    if (!rowAbsolute)
                        row += rowOffset;
                    if (column is < 1 or > 16384 || row is < 1 or > 1048576)
                        return Decline("translated reference leaves the worksheet (Excel would show #REF!)");
                    output.Append(columnAbsolute ? "$" : "").Append(Column(column)).Append(rowAbsolute ? "$" : "").Append(row.ToString(CultureInfo.InvariantCulture));
                    i = end;
                    expectRangeEnd = afterSheet = false;
                    last = Token.Reference;
                    continue;
                }
                if (expectRangeEnd || token.Contains('$') || cellLike.IsMatch(token))
                    return Decline("whole-row/column range or out-of-grid cell-like token");
                // Names and TRUE/FALSE are not relative references; a sheet-qualified
                // name is copied unchanged.
                output.Append(token);
                i = end;
                afterSheet = false;
                last = Token.Other;
                continue;
            }
            if (expectRangeEnd || afterSheet)
                return Decline("incomplete range or sheet-qualified reference");
            if (ch == ':')
            {
                if (last != Token.Reference)
                    return Decline("range operator outside a plain cell-to-cell range");
                output.Append(ch);
                i++;
                expectRangeEnd = true;
                last = Token.Other;
                continue;
            }
            if (ch is '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%' or ',' or ';' or '(' or ')' or ' ' or '\t' or '\r' or '\n')
            {
                output.Append(ch);
                i++;
                last = Token.Other;
                continue;
            }
            return Decline("unsupported character '" + ch + "' (structured, external, implicit-intersection or unknown syntax)");
        }
        if (expectRangeEnd || afterSheet)
            return Decline("incomplete range or sheet-qualified reference");
        return new(output.ToString(), null);
    }

    static int QuotedEnd(string text, int start, char quote)
    {
        for (int i = start + 1; i < text.Length; i++)
        {
            if (text[i] != quote)
                continue;
            if (i + 1 < text.Length && text[i + 1] == quote)
            {
                i++;
                continue;
            }
            return i;
        }
        return -1;
    }

    static int ArrayEnd(string text, int start)
    {
        for (int i = start + 1; i < text.Length; i++)
        {
            if (text[i] == '"')
            {
                i = QuotedEnd(text, i, '"');
                if (i < 0)
                    return -1;
            }
            else if (text[i] is '{' or '[' or '\'')
                return -1;
            else if (text[i] == '}')
                return i;
        }
        return -1;
    }

    static int NumberEnd(string text, int start)
    {
        int i = start;
        while (i < text.Length && char.IsAsciiDigit(text[i]))
            i++;
        if (i < text.Length && text[i] == '.')
        {
            i++;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
                i++;
        }
        if (i < text.Length && text[i] is 'e' or 'E')
        {
            int exponent = i + 1;
            if (exponent < text.Length && text[exponent] is '+' or '-')
                exponent++;
            if (exponent < text.Length && char.IsAsciiDigit(text[exponent]))
            {
                i = exponent;
                while (i < text.Length && char.IsAsciiDigit(text[i]))
                    i++;
            }
        }
        return i;
    }

    static int ColumnNumber(string letters) => letters.ToUpperInvariant().Aggregate(0, (n, x) => n * 26 + x - 'A' + 1);

    // Master ref attributes may cover far more than the 20000-cell selection bound.
    internal static bool TryRange(string? text, out (int C1, int R1, int C2, int R2) range)
    {
        range = default;
        if (string.IsNullOrEmpty(text) || text.Length > 32)
            return false;
        try
        {
            var pair = text.Split(':');
            if (pair.Length is < 1 or > 2)
                return false;
            var a = Address(pair[0]);
            var b = Address(pair[^1]);
            if (a.Col > b.Col || a.Row > b.Row)
                return false;
            range = (a.Col, a.Row, b.Col, b.Row);
            return true;
        }
        catch (ArgumentException) { return false; }
    }

    internal static bool Contains((int C1, int R1, int C2, int R2) range, (int Col, int Row) cell)
        => cell.Col >= range.C1 && cell.Col <= range.C2 && cell.Row >= range.R1 && cell.Row <= range.R2;
}

// Per-scan state for deriving follower formulas while streaming one worksheet. Masters
// precede their followers in worksheet order (the master is the top-left cell of its ref),
// so a single forward pass is enough. Retained master text is bounded.
internal sealed class SharedFormulaTracker
{
    const int MaxGroups = 100_000;
    const long MaxCharacters = 4_000_000;
    sealed record Master(string Address, (int Col, int Row) Cell, (int C1, int R1, int C2, int R2) Range, string Formula);
    readonly Dictionary<string, Master?> masters = new(StringComparer.Ordinal);
    long characters;
    bool overflow;

    internal string? CurrentCell { get; set; }

    internal void ObserveMaster(string? index, string address, string reference, string formula)
    {
        if (index is null)
            return;
        if (masters.ContainsKey(index))
        {
            masters[index] = null;
            return;
        }
        if (masters.Count >= MaxGroups || characters + formula.Length > MaxCharacters)
        {
            overflow = true;
            return;
        }
        Master? master = null;
        try
        {
            var cell = Address(address);
            if (formula.Length > 0 && SharedFormulaTranslator.TryRange(reference, out var range) && range.C1 == cell.Col && range.R1 == cell.Row)
                master = new(address, cell, range, formula);
        }
        catch (ArgumentException) { }
        masters[index] = master;
        characters += formula.Length;
    }

    internal (string? Formula, string Status) Derive(string? index, string address, bool followerHasText)
    {
        if (followerHasText)
            return (null, "not expanded: follower carries formula text without a master ref");
        if (index is null)
            return (null, "not expanded: shared formula index missing");
        if (!masters.TryGetValue(index, out var master))
            return (null, overflow ? "not expanded: retained shared-master limit reached" : "not expanded: no master for this shared index precedes the follower in the worksheet");
        if (master is null)
            return (null, "not expanded: duplicate or malformed shared master for this index");
        var cell = Address(address);
        if (!SharedFormulaTranslator.Contains(master.Range, cell))
            return (null, "not expanded: follower outside the master ref range");
        var result = SharedFormulaTranslator.Translate(master.Formula, cell.Row - master.Cell.Row, cell.Col - master.Cell.Col);
        return result.Formula is null
            ? (null, "not expanded: " + result.Declined)
            : (result.Formula, "derived from shared master " + master.Address + " by relative-reference translation; not stored text");
    }
}

public sealed partial class WorkbookReader
{
    // Rows outside the requested window are not parsed into cells, but their shared
    // masters are still needed to derive followers inside the window.
    static void ObserveSkippedNode(XmlReader reader, SharedFormulaTracker shared)
    {
        if (reader.NodeType != XmlNodeType.Element || reader.NamespaceURI != S.NamespaceName)
            return;
        if (reader.LocalName == "c")
            shared.CurrentCell = reader.GetAttribute("r");
        else if (reader.LocalName == "f")
            ObserveMasterElement(reader, shared.CurrentCell, shared);
    }

    static void ObserveUnselectedCell(XmlReader cell, string address, SharedFormulaTracker shared)
    {
        while (cell.Read())
        {
            if (cell.NodeType == XmlNodeType.Element && cell.LocalName == "f" && cell.NamespaceURI == S.NamespaceName)
            {
                ObserveMasterElement(cell, address, shared);
                return;
            }
        }
    }

    static void ObserveMasterElement(XmlReader formula, string? address, SharedFormulaTracker shared)
    {
        if (address is null || formula.GetAttribute("t") != "shared" || formula.GetAttribute("ref") is not string reference)
            return;
        string? index = formula.GetAttribute("si");
        string text;
        // An oversized master outside the selection must not fail the read; its followers
        // are reported as not expanded instead (an empty text marks the master malformed).
        try { text = BoundedElementText(formula); }
        catch (FoliraException e) when (e.Code == "item_limit") { text = ""; }
        shared.ObserveMaster(index, address, reference, text);
    }
}

// Editing-side view of worksheet formulas. A shared group is accepted only when every
// member's effective formula is certain; edits must leave group cells untouched.
internal static class SharedFormulaEditing
{
    static readonly XNamespace S = ReadingPackage.S;

    static FoliraException Refuse(string message) => new("unsupported_edit", message, "Create a supported simple document or copy the original unchanged; no transformed output was published.");

    // Address -> effective formula, or null when the formula carries attributes other than
    // a well-formed shared group or calculate-always (array, data table, ...) or a follower
    // cannot be translated with certainty.
    internal static Dictionary<string, string?> EffectiveFormulas(XDocument sheet)
    {
        var result = new Dictionary<string, string?>(StringComparer.Ordinal);
        var masters = new Dictionary<string, (string Address, (int Col, int Row) Cell, (int C1, int R1, int C2, int R2) Range, string Text)?>(StringComparer.Ordinal);
        foreach (var cell in sheet.Descendants(S + "c"))
        {
            var formula = cell.Element(S + "f");
            if (formula is null)
                continue;
            string address = (string?)cell.Attribute("r") ?? throw Refuse("Formula cell without an address.");
            // ca (calculate always) only schedules recalculation of volatile formulas such as
            // NOW() or OFFSET(); it does not change the formula text, so it is not uncertain.
            var attributes = formula.Attributes().Where(a => a.Name != "ca").ToArray();
            if (attributes.Length == 0 || attributes is [{ Value: "normal" } only] && only.Name == "t")
            {
                result.Add(address, formula.Value);
                continue;
            }
            string? index = (string?)formula.Attribute("si"), reference = (string?)formula.Attribute("ref");
            bool shared = (string?)formula.Attribute("t") == "shared" && index is not null &&
                attributes.All(a => a.Name.NamespaceName.Length == 0 && a.Name.LocalName is "t" or "si" or "ref");
            if (!shared)
            {
                result.Add(address, null);
                continue;
            }
            var position = Address(address);
            if (reference is not null)
            {
                bool valid = SharedFormulaTranslator.TryRange(reference, out var range) && range.C1 == position.Col && range.R1 == position.Row &&
                    formula.Value.Length > 0 && !masters.ContainsKey(index!);
                masters[index!] = valid ? (address, position, range, formula.Value) : null;
                result.Add(address, valid ? formula.Value : null);
                continue;
            }
            if (formula.Value.Length > 0 || !masters.TryGetValue(index!, out var master) || master is null || !SharedFormulaTranslator.Contains(master.Value.Range, position))
            {
                result.Add(address, null);
                continue;
            }
            result.Add(address, SharedFormulaTranslator.Translate(master.Value.Text, position.Row - master.Value.Cell.Row, position.Col - master.Value.Cell.Col).Formula);
        }
        return result;
    }

    internal static void ValidateForEdit(XDocument sheet)
    {
        if (EffectiveFormulas(sheet).Values.Any(v => v is null))
            throw Refuse("Array, data-table, attributed and shared formulas whose follower text cannot be derived with certainty are outside targeted editing support.");
    }

    // Masters, followers and every cell inside a master ref range are refused, including
    // style-only and clear requests, so existing groups are never split or rewritten.
    internal static void RefuseTouched(XDocument sheet, IEnumerable<string> addresses)
    {
        var members = new HashSet<string>(StringComparer.Ordinal);
        var ranges = new List<(int C1, int R1, int C2, int R2)>();
        foreach (var formula in sheet.Descendants(S + "f").Where(f => (string?)f.Attribute("t") == "shared"))
        {
            if ((string?)formula.Parent?.Attribute("r") is string address)
                members.Add(address);
            if (SharedFormulaTranslator.TryRange((string?)formula.Attribute("ref"), out var range))
                ranges.Add(range);
        }
        if (members.Count == 0)
            return;
        foreach (string address in addresses)
        {
            var position = Address(address);
            if (members.Contains(address) || ranges.Any(r => SharedFormulaTranslator.Contains(r, position)))
                throw Refuse("Cell " + address + " belongs to a shared-formula group (master, follower or master ref range); editing it would split the group and is refused. Edit cells outside shared-formula groups.");
        }
    }
}
