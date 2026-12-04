using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WorkbookReader
{
    internal const string ValueSearchScope = "decoded stored values and formula caches (not recalculated, not displayed text); supported date/time interpretations are also compared; formula text is not searched";

    internal static void ValidateValueSearch(string[]? sheets, string query, string match, int? headerRow, int contextCells, int contextChars, int maxMatches)
    {
        if (query is null || query.Length is < 1 or > 1000)
            throw new InputException("query must contain 1..1000 characters.");
        TextMatch.Validate(match, TextMatch.ValueModes, "match");
        TextMatch.RequireUsableExpected(query, match, "query");
        if (sheets is not null && (sheets.Length > 16 || sheets.Any(s => string.IsNullOrWhiteSpace(s) || s.Length > 128) || sheets.Distinct(StringComparer.Ordinal).Count() != sheets.Length))
            throw new InputException("sheets: omit it for all worksheets or name 1..16 distinct worksheets.");
        if (headerRow is < 1 or > 1048576 || contextCells is < 0 or > 32 || contextChars is < 16 or > 2000 || maxMatches is < 1 or > 5000)
            throw new InputException("Bounds: headerRow 1..1048576, contextCells 0..32, contextChars 16..2000, maxMatches 1..5000.");
    }

    // Characters of buffered match output per sheet before falling back to a second scan.
    internal const long SearchBufferCharacters = 8_000_000;

    // One streaming pass per sheet: matches within the remaining maxMatches budget are
    // buffered while the sheet is counted, so the complete count still precedes them. If the
    // buffered output would exceed SearchBufferCharacters, the buffer is dropped and the
    // listed matches are produced by a second pass, as before; memory stays bounded.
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
            int count = 0, replaceable = 0;
            long buffered = 0;
            List<object>? buffer = [];
            foreach (var row in Rows(sheet, ct))
                foreach (var cell in row.Cells)
                {
                    string? on = MatchedOn(cell, query, match);
                    if (on is null)
                        continue;
                    count++;
                    if (Replaceable(cell, on))
                        replaceable++;
                    if (buffer is null || count > remaining)
                        continue;
                    buffered += (cell.Value?.Length ?? 0) + (cell.RawValue?.Length ?? 0) + (cell.Formula?.Length ?? 0) + (long)(contextCells + 1) * contextChars;
                    if (buffered > SearchBufferCharacters)
                    {
                        buffer = null;
                        continue;
                    }
                    buffer.Add(SearchMatch(sheet, part, row.Row, row.Cells, cell, on, headers, contextCells, contextChars));
                }
            int listed = Math.Min(count, remaining);
            yield return new
            {
                sheet,
                summary = true,
                matchCount = count,
                replaceableCount = replaceable,
                listed,
                truncated = listed < count,
                reason = listed < count ? "max_matches" : null,
                headerRow,
                matching
            };
            if (listed == 0)
                continue;
            remaining -= listed;
            if (buffer is not null)
            {
                foreach (var item in buffer)
                    yield return item;
                continue;
            }
            int emitted = 0;
            foreach (var row in Rows(sheet, ct))
            {
                foreach (var cell in row.Cells)
                {
                    string? on = MatchedOn(cell, query, match);
                    if (on is null)
                        continue;
                    yield return SearchMatch(sheet, part, row.Row, row.Cells, cell, on, headers, contextCells, contextChars);
                    if (++emitted == listed)
                        break;
                }
                if (emitted == listed)
                    break;
            }
        }
    }

    object SearchMatch(string sheet, string part, int row, List<StoredCell> cells, StoredCell cell, string on, Dictionary<int, string>? headers, int contextCells, int contextChars) => new
    {
        sheet,
        address = cell.Address,
        row,
        locator = part + "#" + cell.Address,
        rowLocator = part + "#row:" + row,
        header = headers is null ? null : Header(headers, Address(cell.Address).Col, contextChars),
        matchedOn = on,
        cell = CompactCell(cell),
        rowContext = RowContext(cells, cell, headers, contextCells, contextChars)
    };

    // The original two-pass listing, kept as the parity reference for verification.
    internal IEnumerable<object> SearchValuesTwoPass(string[]? sheets, string query, string match, int? headerRow, int contextCells, int contextChars, int maxMatches, CancellationToken ct)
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
            int count = 0, replaceable = 0;
            foreach (var row in Rows(sheet, ct))
            {
                count += row.Cells.Count(c => MatchedOn(c, query, match) is not null);
                replaceable += row.Cells.Count(c => Replaceable(c, MatchedOn(c, query, match)));
            }
            int listed = Math.Min(count, remaining);
            yield return new
            {
                sheet,
                summary = true,
                matchCount = count,
                replaceableCount = replaceable,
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

    // The cells replace_values would change: stored text constants matched on their value.
    static bool Replaceable(StoredCell cell, string? on) => on == "value" && cell.ValueType == "string" && cell.FormulaType is null;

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
