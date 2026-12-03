using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WorkbookReader
{
    internal const string ValueSearchScope = "decoded stored values and formula caches (not recalculated, not displayed text); supported date/time interpretations are also compared; formula text is not searched";

    internal static void ValidateValueSearch(string[]? sheets, string query, string match, int? headerRow, int contextCells, int contextChars, int maxMatches)
    {
        if (query is null || query.Length is < 1 or > 1000)
            throw new ArgumentException("query must contain 1..1000 characters");
        TextMatch.Validate(match, TextMatch.ValueModes, "match");
        TextMatch.RequireUsableExpected(query, match, "query");
        if (sheets is not null && (sheets.Length > 16 || sheets.Any(s => string.IsNullOrWhiteSpace(s) || s.Length > 128) || sheets.Distinct(StringComparer.Ordinal).Count() != sheets.Length))
            throw new ArgumentException("sheets: omit for all worksheets or name 1..16 distinct worksheets");
        if (headerRow is < 1 or > 1048576 || contextCells is < 0 or > 32 || contextChars is < 16 or > 2000 || maxMatches is < 1 or > 5000)
            throw new ArgumentException("headerRow 1..1048576, contextCells 0..32, contextChars 16..2000, maxMatches 1..5000");
    }

    // Two streaming passes per sheet, as find_rows: a complete count precedes the listed
    // matches, then listing stops once the remaining maxMatches budget is used.
    public IEnumerable<object> SearchValues(string[]? sheets, string query, string match, int? headerRow, int contextCells, int contextChars, int maxMatches, CancellationToken ct)
    {
        ValidateValueSearch(sheets, query, match, headerRow, contextCells, contextChars, maxMatches);
        string[] targets = sheets is null || sheets.Length == 0 ? Sheets.Select(s => s.Name).ToArray() : sheets;
        foreach (string sheet in targets)
            Sheet(sheet);
        string matching = TextMatch.Describe(match) + "; " + ValueSearchScope;
        int remaining = maxMatches;
        foreach (string sheet in targets)
        {
            ct.ThrowIfCancellationRequested();
            string part = Sheet(sheet).Part;
            var headers = headerRow is int h ? SearchHeaders(sheet, h, ct) : null;
            int count = 0;
            foreach (var row in Rows(sheet, ct))
                count += row.Cells.Count(c => MatchedOn(c, query, match) is not null);
            int listed = Math.Min(count, remaining);
            yield return new
            {
                sheet,
                summary = true,
                matchCount = count,
                listed,
                truncated = listed < count,
                reason = listed < count ? "max_matches" : null,
                headerRow,
                matching
            };
            if (listed == 0)
                continue;
            remaining -= listed;
            int emitted = 0;
            foreach (var row in Rows(sheet, ct))
            {
                foreach (var cell in row.Cells)
                {
                    string? on = MatchedOn(cell, query, match);
                    if (on is null)
                        continue;
                    int column = Address(cell.Address).Col;
                    yield return new
                    {
                        sheet,
                        address = cell.Address,
                        row = row.Row,
                        locator = part + "#" + cell.Address,
                        rowLocator = part + "#row:" + row.Row,
                        header = headers is null ? null : Header(headers, column, contextChars),
                        matchedOn = on,
                        cell = CompactCell(cell),
                        rowContext = RowContext(row.Cells, cell, headers, contextCells, contextChars)
                    };
                    if (++emitted == listed)
                        break;
                }
                if (emitted == listed)
                    break;
            }
        }
    }

    static string? MatchedOn(StoredCell cell, string query, string match)
    {
        if (TextMatch.Matches(cell.Value, query, match))
            return "value";
        if (cell.Interpretation is not null && TextMatch.Matches(cell.Interpretation, query, match))
            return "interpretation";
        return null;
    }

    Dictionary<int, string> SearchHeaders(string sheet, int headerRow, CancellationToken ct)
    {
        var headers = new Dictionary<int, string>();
        foreach (var row in Rows(sheet, ct, headerRow, headerRow))
            foreach (var cell in row.Cells.Where(c => c.Value is not null))
                headers[Address(cell.Address).Col] = cell.Value!;
        return headers;
    }

    static object? Header(Dictionary<int, string> headers, int column, int limit)
    {
        if (!headers.TryGetValue(column, out var text))
            return null;
        return text.Length <= limit ? text : new { text = text[..limit], truncated = true, length = text.Length };
    }

    // Context is supplementary: long values are shortened explicitly with their full length,
    // never silently. The matched cell itself is always returned whole.
    static object RowContext(List<StoredCell> cells, StoredCell matched, Dictionary<int, string>? headers, int contextCells, int contextChars)
    {
        var others = cells.Where(c => c.Address != matched.Address && (c.ValueType != "blank" || c.FormulaType is not null)).ToList();
        return new
        {
            populatedCells = others.Count,
            listed = Math.Min(others.Count, contextCells),
            truncated = others.Count > contextCells,
            cells = others.Take(contextCells).Select(c =>
            {
                var item = new Dictionary<string, object?> { ["Address"] = c.Address, ["ValueType"] = c.ValueType };
                if (headers is not null && Header(headers, Address(c.Address).Col, contextChars) is { } header)
                    item["header"] = header;
                if (c.Value is not null)
                {
                    item["Value"] = c.Value.Length <= contextChars ? c.Value : c.Value[..contextChars];
                    if (c.Value.Length > contextChars)
                    {
                        item["ValueTruncated"] = true;
                        item["ValueLength"] = c.Value.Length;
                    }
                }
                if (c.Interpretation is not null)
                    item["Interpretation"] = c.Interpretation;
                if (c.FormulaType is not null)
                    item["FormulaType"] = c.FormulaType;
                return item;
            }).ToArray()
        };
    }
}
