using ModelContextProtocol;
using System.ComponentModel;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// replace_values: replaces stored text constants found with the search_values match modes.
// Formula cells (including their cached text) are never changed. expectedCount guards
// against unintended mass edits: any other number of matching cells writes nothing.
public static partial class PackageWriter
{
    public const int MaxReplacements = 5000;
    const int ReportedReplacements = 500;
    const int ReportedText = 200;

    sealed record Replacement(string Sheet, string Address, string Before, string After);

    static object Clip(string text) => text.Length <= ReportedText ? text : new { text = text[..ReportedText], truncated = true, length = text.Length };

    public static (IReadOnlyList<string> Notes, object Report) ReplaceValues(string source, string output, string find, string replacement, int expectedCount,
        string match, string[]? sheets, RangeSelection[]? ranges, CancellationToken ct)
    {
        Require(find is { Length: >= 1 and <= 1000 }, "find must contain 1..1000 characters");
        Require(replacement is { Length: <= 32767 }, "replacement max32767 characters");
        Text(replacement);
        TextMatch.Validate(match, TextMatch.ValueModes, "match");
        TextMatch.RequireUsableExpected(find, match, "find");
        Require(expectedCount is >= 1 and <= MaxReplacements, "expectedCount 1.." + MaxReplacements);
        Require(sheets is null || ranges is null, "Use sheets or ranges, not both");
        Require(sheets is null || sheets.Length is >= 1 and <= 16 && sheets.Distinct(StringComparer.Ordinal).Count() == sheets.Length, "sheets: 1..16 distinct names");
        Require(ranges is null || ranges.Length is >= 1 and <= 8 && ranges.All(r => r is not null && !string.IsNullOrWhiteSpace(r.Sheet)), "ranges: 1..8 {sheet, range} objects");
        var rectangles = ranges?.Select(r => (r.Sheet, Area: ReadingPackage.Rectangle(r.Range))).ToArray();
        bool contains = match is "contains" or "containsCaseInsensitive";
        var comparison = match is "caseInsensitive" or "trimmedCaseInsensitive" or "containsCaseInsensitive" ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var found = new List<Replacement>();
        int formulaCaches = 0;
        using (var reader = new WorkbookReader(source))
        {
            string[] targets = sheets ?? rectangles?.Select(r => r.Sheet).Distinct(StringComparer.Ordinal).ToArray() ?? reader.Sheets.Select(s => s.Name).ToArray();
            foreach (string sheet in targets)
            {
                if (!reader.Sheets.Any(s => s.Name == sheet))
                    throw new FoliraException("sheet_not_found", "The selected worksheet does not exist or is not a supported worksheet.", "Inspect workbook sheets and use a returned worksheet name.");
                var areas = rectangles?.Where(r => r.Sheet == sheet).Select(r => r.Area).ToArray();
                int minRow = areas?.Min(a => a.R1) ?? 1, maxRow = areas?.Max(a => a.R2) ?? 1_048_576;
                foreach (var row in reader.Rows(sheet, ct, minRow, maxRow))
                    foreach (var cell in row.Cells)
                    {
                        if (cell.ValueType != "string" || !TextMatch.Matches(cell.Value, find, match))
                            continue;
                        var position = ReadingPackage.Address(cell.Address);
                        if (areas is not null && !areas.Any(a => SharedFormulaTranslator.Contains(a, position)))
                            continue;
                        if (cell.FormulaType is not null)
                        {
                            formulaCaches++;
                            continue;
                        }
                        if (found.Count == MaxReplacements)
                            throw new FoliraException("count_mismatch", $"More than {MaxReplacements} cells match; nothing was replaced.", "Narrow sheets/ranges or the match; one call replaces at most " + MaxReplacements + " cells.");
                        string after = contains ? cell.Value!.Replace(find, replacement, comparison) : replacement;
                        Require(after.Length <= 32767, "Replaced text of " + sheet + "!" + cell.Address + " would exceed 32767 characters");
                        found.Add(new(sheet, cell.Address, cell.Value!, after));
                    }
            }
        }
        if (found.Count != expectedCount)
            throw new FoliraException("count_mismatch",
                $"{found.Count} cells match, but expectedCount is {expectedCount}; nothing was replaced. First matches: " +
                string.Join("; ", found.Take(20).Select(f => f.Sheet + "!" + f.Address)) + (found.Count > 20 ? "; ..." : "") + ".",
                "Count with search_values (same match mode and sheets): the sum of its summary replaceableCount values is the count to expect; then retry with that count or narrower sheets/ranges.");
        RefuseRichText(source, found);
        var input = new WorkbookInput([.. found.GroupBy(f => f.Sheet, StringComparer.Ordinal).Select(g => new SheetInput(g.Key, [.. g.Select(f => new CellInput(f.Address, text: f.After))]))]);
        Require(input.sheets.Length <= 20, "Replacements span more than 20 sheets; narrow the sheets");
        var notes = Workbook(source, output, input, true);
        return (notes, new
        {
            replaced = found.Count,
            expectedCount,
            matching = TextMatch.Describe(match) + (contains ? "; every occurrence inside a matching value is replaced" : "; the whole cell value is replaced") + "; stored text constants only, formulas and their caches are never changed",
            formulaCachesNotReplaced = formulaCaches,
            listed = Math.Min(found.Count, ReportedReplacements),
            truncated = found.Count > ReportedReplacements,
            replacements = found.Take(ReportedReplacements).Select(f => new { sheet = f.Sheet, address = f.Address, before = Clip(f.Before), after = Clip(f.After) }).ToArray()
        });
    }

    // Rich-text runs would be flattened by a plain replacement, so such cells are refused.
    static void RefuseRichText(string source, List<Replacement> found)
    {
        if (found.Count == 0)
            return;
        using var zip = ReadingPackage.Open(source);
        HashSet<int> rich = [];
        if (zip.GetEntry("xl/sharedStrings.xml") is not null)
            rich = ReadingPackage.Load(zip, "xl/sharedStrings.xml").Root!.Elements(S + "si").Select((si, i) => (si, i)).Where(p => p.si.Elements(S + "r").Any()).Select(p => p.i).ToHashSet();
        using var reader = new WorkbookReader(source);
        foreach (var group in found.GroupBy(f => f.Sheet))
        {
            var part = reader.Sheets.Single(s => s.Name == group.Key).Part;
            var addresses = group.Select(f => f.Address).ToHashSet(StringComparer.Ordinal);
            foreach (var cell in ReadingPackage.Load(zip, part).Descendants(S + "c").Where(c => addresses.Contains((string?)c.Attribute("r") ?? "")))
            {
                bool runs = (string?)cell.Attribute("t") == "s" ? int.TryParse(cell.Element(S + "v")?.Value, out int index) && rich.Contains(index) : cell.Element(S + "is")?.Elements(S + "r").Any() == true;
                if (runs)
                    Refuse("Cell " + group.Key + "!" + (string?)cell.Attribute("r") + " holds rich text (formatted runs) that a plain replacement would flatten; replace it with edit_workbook if the formatting may be lost.");
            }
        }
    }
}

public partial class Tools
{
    [McpServerTool(Name = "replace_values", Title = "Replace workbook values",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Replace stored XLSX text constants matching find (search_values match modes; default exact, contains modes replace every occurrence) in all/selected sheets or ranges. Formulas never change. expectedCount must equal the matching cell count or nothing is written. expectedRevision+outputPath required; reports each replacement; max 5000.")]
    public Task<CallToolResult> ReplaceValues(string path, string outputPath, string expectedRevision, string find, string replacement, int expectedCount, [ValueModes] string match = "exact", string[]? sheets = null, RangeSelection[]? ranges = null, bool overwrite = false, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => WriteGuard(async () =>
        {
            IReadOnlyList<string> notes = [];
            object report = new { };
            var published = await Writes.Write(outputPath, ".xlsx", path, expectedRevision, overwrite, cancellationToken, async (source, output) =>
            {
                (notes, report) = PackageWriter.ReplaceValues(source!, output, find, replacement, expectedCount, match, sheets, ranges, cancellationToken);
                string first;
                using (var reader = new WorkbookReader(output))
                    first = reader.Sheets[0].Name;
                await Writes.Recalculate(output, first, cancellationToken);
            });
            var result = JsonSerializer.SerializeToNode(WithNotes(published, notes))!.AsObject();
            result["replacement"] = JsonSerializer.SerializeToNode(report);
            return result;
        }, progress);
}
