using System.Globalization;
using System.Text.Json.Serialization;
using static Folira.ReadingPackage;

namespace Folira;

// Lower-case JSON names keep the MCP input schema explicit, as for RangeSelection.
public record ColumnFilter(
    [property: JsonPropertyName("header")] string Header,
    [property: JsonPropertyName("value")] string Value,
    [property: JsonPropertyName("match"), ValueModes] string Match = "exact");

// Opt-in text matching for lookups and value search. "exact" is ordinal equality of the
// decoded stored/cached string, exactly as the original find_rows contract.
internal static class TextMatch
{
    internal static readonly string[] HeaderModes = AllowedValueSets.Values(new HeaderModesAttribute());
    internal static readonly string[] ValueModes = AllowedValueSets.Values(new ValueModesAttribute());

    static bool Trims(string mode) => mode is "trimmed" or "trimmedCaseInsensitive";

    static bool IgnoresCase(string mode) => mode is "caseInsensitive" or "trimmedCaseInsensitive" or "containsCaseInsensitive";

    static bool IsContains(string mode) => mode is "contains" or "containsCaseInsensitive";

    internal static void Validate(string mode, string[] allowed, string what)
    {
        if (!allowed.Contains(mode, StringComparer.Ordinal))
            throw new InputException(what + " must be one of " + string.Join(", ", allowed) + ".");
    }

    // Key used to group header cells; the comparer supplies case folding.
    internal static string Normalize(string text, string mode) => Trims(mode) ? text.Trim() : text;

    internal static StringComparer Comparer(string mode) => IgnoresCase(mode) ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;

    internal static bool Matches(string? candidate, string expected, string mode)
    {
        if (candidate is null)
            return false;
        var comparison = IgnoresCase(mode) ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        if (IsContains(mode))
            return candidate.Contains(expected, comparison);
        return string.Equals(Normalize(candidate, mode), Normalize(expected, mode), comparison);
    }

    internal static void RequireUsableExpected(string expected, string mode, string what)
    {
        if (IsContains(mode) && expected.Length == 0 || Trims(mode) && expected.Trim().Length == 0)
            throw new InputException(what + " must not be empty or whitespace-only under " + mode + " matching.");
    }

    internal static string Describe(string mode) => mode switch
    {
        "exact" => "exact ordinal, no trimming or case folding",
        "trimmed" => "ordinal after removing leading/trailing Unicode whitespace (including no-break space) from both sides",
        "caseInsensitive" => "ordinal ignore-case (invariant simple case mapping), no trimming",
        "trimmedCaseInsensitive" => "ordinal ignore-case after removing leading/trailing Unicode whitespace from both sides",
        "contains" => "ordinal substring, case-sensitive, no trimming",
        "containsCaseInsensitive" => "ordinal substring, ignore-case (invariant simple case mapping), no trimming",
        _ => throw new InputException("Unknown match mode " + mode + ".")
    };
}

public sealed partial class WorkbookReader
{
    // The original exact lookup stays on Find; this path serves explicit loose header/key
    // matching and additional AND filters. With exact modes and no filters it produces
    // the same items as Find (checked by excel-direct-test).
    const string EmptyColumns = "columns must name 1..32 headers whose values to return; an empty list would return rows without values. Use read to read whole rows.";
    // key null accepts any row with a value in the key column; fillColor keeps rows with at least
    // one cell of that fill, whatever its column; visibleOnly leaves out hidden rows.
    public IEnumerable<object> FindMatching(string[] sheets, string keyHeader, string? key, string[] columns, int? headerRow, CancellationToken ct,
        string keyType = "stored", string format = "compact", string headerMatch = "exact", string keyMatch = "exact", ColumnFilter[]? filters = null, string? fillColor = null, bool visibleOnly = false)
    {
        if (columns is { Length: 0 }) throw new InputException(EmptyColumns);
        if (sheets is null || columns is null || sheets.Length is < 1 or > 16 || sheets.Any(s => string.IsNullOrWhiteSpace(s) || s.Length > 128) ||
            columns.Length > 32 || string.IsNullOrWhiteSpace(keyHeader) || keyHeader.Length > 128 || key?.Length > 64000 || columns.Any(c => string.IsNullOrWhiteSpace(c) || c.Length > 128))
            throw new InputException("Lookup bounds: sheets 1..16 names, keyHeader 1..128 characters, key up to 64000 characters, columns 1..32 names of 1..128 characters.");
        if (keyType is not ("stored" or "date"))
            throw new InputException("keyType must be stored or date.");
        if (format is not ("compact" or "detailed" or "table"))
            throw new InputException("format must be table, compact or detailed.");
        TextMatch.Validate(headerMatch, TextMatch.HeaderModes, "headerMatch");
        TextMatch.Validate(keyMatch, TextMatch.ValueModes, "keyMatch");
        if (keyType == "date" && keyMatch != "exact")
            throw new InputException("keyMatch must be exact for keyType date; date keys already match a whole calendar day.");
        if (key is null && (keyType != "stored" || keyMatch != "exact"))
            throw new InputException("keyType and keyMatch need a key; with key null every row with a value in the key column matches.");
        fillColor = FillFilter(fillColor);
        if (key is not null && keyType == "stored")
            TextMatch.RequireUsableExpected(key, keyMatch, "key");
        filters ??= [];
        if (filters.Length > 8 || filters.Any(f => f is null || string.IsNullOrWhiteSpace(f.Header) || f.Header.Length > 128 || f.Value is null || f.Value.Length > 64000))
            throw new InputException("filters: at most 8, each with a header of 1..128 characters and a value of at most 64000 characters.");
        foreach (var filter in filters)
        {
            TextMatch.Validate(filter.Match, TextMatch.ValueModes, "filter match");
            TextMatch.RequireUsableExpected(filter.Value, filter.Match, "filter value");
        }
        if (headerRow is < 1 or > 1048576)
            throw new InputException("headerRow must be 1..1048576; omit it to detect the header in rows 1..50.");
        DateOnly dateKey = default;
        if (keyType == "date" && (key!.Length != 10 || !DateOnly.TryParseExact(key, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out dateKey)))
            throw new InputException("With keyType date, key must be a real calendar date written yyyy-MM-dd.");
        bool legacyText = headerMatch == "exact" && keyMatch == "exact" && filters.Length == 0 && key is not null && fillColor is null && !visibleOnly;
        string matching = LookupMatching(key is null ? "any" : keyType, headerMatch, keyMatch, filters.Length);
        var comparer = TextMatch.Comparer(headerMatch);
        string HeaderKey(string text) => TextMatch.Normalize(text, headerMatch);
        bool KeyMatches(StoredCell cell) => key is null ? cell.ValueType != "blank" : keyType == "stored" ? TextMatch.Matches(cell.Value, key, keyMatch) : LookupCalendarDate(cell) == dateKey;
        foreach (string sheet in sheets)
        {
            ct.ThrowIfCancellationRequested();
            var needed = new[] { keyHeader }.Concat(columns).Concat(filters.Select(f => f.Header)).Select(HeaderKey).Distinct(comparer).ToArray();
            var candidates = new List<(int Row, Dictionary<string, List<(int Column, string Stored)>> Map)>();
            foreach (var row in Rows(sheet, ct, headerRow ?? 1, headerRow ?? 50))
            {
                if (headerRow.HasValue && row.Row != headerRow)
                    continue;
                var map = new Dictionary<string, List<(int Column, string Stored)>>(comparer);
                foreach (var cell in row.Cells.Where(c => c.Value is not null))
                {
                    string normalized = HeaderKey(cell.Value!);
                    if (!map.TryGetValue(normalized, out var list))
                        map[normalized] = list = [];
                    list.Add((Address(cell.Address).Col, cell.Value!));
                }
                if (needed.All(map.ContainsKey))
                    candidates.Add((row.Row, map));
            }
            if (candidates.Count != 1 || needed.Any(h => candidates[0].Map[h].Count != 1))
            {
                yield return HeaderFailure(sheet, candidates, needed, legacyText, headerMatch, matching);
                continue;
            }
            var found = candidates[0];
            int ColumnOf(string header) => found.Map[HeaderKey(header)][0].Column;
            int keyColumn = ColumnOf(keyHeader);
            var filterColumns = filters.Select(f => (Filter: f, Column: ColumnOf(f.Header))).ToArray();
            var testColumns = filterColumns.Select(f => f.Column).Append(keyColumn).ToHashSet();
            // A fill counts in every column, so that scan parses whole rows.
            var scanned = fillColor is null ? testColumns : null;
            bool RowMatches(List<StoredCell> cells)
            {
                StoredCell? At(int column) => cells.FirstOrDefault(c => Address(c.Address).Col == column);
                return At(keyColumn) is { } keyCell && KeyMatches(keyCell) &&
                    filterColumns.All(f => TextMatch.Matches(At(f.Column)?.Value, f.Filter.Value, f.Filter.Match));
            }
            // Complete count first; the second scan streams matching rows without retaining
            // all selected cells, so a page never implies uniqueness early.
            int matches = 0, hiddenMatches = 0;
            var colors = new SortedDictionary<string, int>(StringComparer.Ordinal);
            foreach (var row in Rows(sheet, ct, found.Row + 1, selectedColumns: scanned))
            {
                if (!RowMatches(row.Cells)) continue;
                if (fillColor is not null)
                {
                    var used = row.Cells.Select(c => c.FillColor).OfType<string>().Distinct().ToArray();
                    foreach (string color in used) colors[color] = colors.GetValueOrDefault(color) + 1;
                    if (!used.Contains(fillColor)) continue;
                }
                if (visibleOnly && IsHidden(sheet, row.Row)) hiddenMatches++;
                else matches++;
            }
            var summary = LookupSummary(sheet, found.Row, matches, key is null, matching, legacyText, headerMatch, keyMatch, filterColumns, needed, found.Map);
            if (summary is Dictionary<string, object?> loose)
            {
                if (fillColor is not null) loose["fillColor"] = fillColor;
                // Nothing has this fill: the fills there are, as rows per colour.
                if (fillColor is not null && matches + hiddenMatches == 0) loose["fillColorsFound"] = colors.OrderByDescending(c => c.Value).Take(12).ToDictionary(c => c.Key, c => c.Value);
                if (visibleOnly) loose["hiddenMatchesLeftOut"] = hiddenMatches;
            }
            yield return summary;
            var outputColumns = columns.Distinct(StringComparer.Ordinal).ToArray();
            var selected = outputColumns.Select(ColumnOf).Concat(testColumns).ToHashSet();
            foreach (var row in Rows(sheet, ct, found.Row + 1, selectedColumns: fillColor is null ? selected : null))
            {
                if (!RowMatches(row.Cells) || visibleOnly && IsHidden(sheet, row.Row) || fillColor is not null && !row.Cells.Any(c => c.FillColor == fillColor))
                    continue;
                yield return LookupRow(sheet, row.Row, row.Cells, outputColumns.Select(header => (header, ColumnOf(header))), format, fillColor);
            }
        }
    }

    static string LookupMatching(string keyType, string headerMatch, string keyMatch, int filterCount)
    {
        string key = keyType == "any" ? "key: none; every row with a value in the key column" : keyType == "stored"
            ? "key: " + TextMatch.Describe(keyMatch) + " on decoded stored/cached values; not displayed text"
            : "key: whole calendar day from supported stored/cache date interpretations or timezone-free ISO date cells; no timezone conversion; formula caches may be stale";
        string filters = filterCount == 0 ? "" : "; " + filterCount + " filter(s) combined with AND, each using its own match mode on decoded stored/cached values; absent cells never match";
        return key + "; headers: " + TextMatch.Describe(headerMatch) + "; detected headers scan rows 1..50" + filters;
    }

    static object HeaderFailure(string sheet, List<(int Row, Dictionary<string, List<(int Column, string Stored)>> Map)> candidates, string[] needed,
        bool legacyText, string headerMatch, string matching)
    {
        string status = candidates.Count == 0 ? "header_not_found" : "ambiguous_header";
        int[] candidateRows = candidates.Select(x => x.Row).ToArray();
        if (legacyText)
            return new
            {
                sheet,
                status,
                candidateRows,
                duplicateHeaders = candidates.SelectMany(x => x.Map.Where(h => needed.Contains(h.Key) && h.Value.Count > 1)
                    .Select(h => new { row = x.Row, header = h.Key, columnIndices = h.Value.Select(v => v.Column).ToList() })).ToArray(),
                matching = "exact ordinal, no trimming; detected headers scan rows 1..50"
            };
        // Loose header matching can make distinct stored headers collide; every colliding
        // stored text is reported and no column is chosen.
        return new
        {
            sheet,
            status,
            candidateRows,
            duplicateHeaders = candidates.SelectMany(x => needed.Where(h => x.Map[h].Count > 1)
                .Select(h => new { row = x.Row, header = h, storedHeaders = x.Map[h].Select(v => v.Stored).ToArray(), columnIndices = x.Map[h].Select(v => v.Column).ToArray() })).ToArray(),
            headerMatch,
            matching
        };
    }

    static object LookupSummary(string sheet, int headerRow, int matches, bool anyKey, string matching, bool legacyText, string headerMatch, string keyMatch,
        (ColumnFilter Filter, int Column)[] filters, string[] needed, Dictionary<string, List<(int Column, string Stored)>> map)
    {
        string status = anyKey ? matches > 0 ? "rows_found" : "no_rows_found" : matches > 1 ? "duplicate_key" : matches == 1 ? "unique_key" : "key_not_found";
        if (legacyText)
            return new
            {
                sheet,
                status,
                headerRow,
                matchCount = matches,
                summary = true
            };
        return new Dictionary<string, object?>
        {
            ["sheet"] = sheet,
            ["status"] = status,
            ["headerRow"] = headerRow,
            ["matchCount"] = matches,
            ["matching"] = matching,
            ["headerMatch"] = headerMatch,
            ["keyMatch"] = keyMatch,
            ["resolvedHeaders"] = needed.Select(h => new { header = h, storedHeader = map[h][0].Stored, column = Column(map[h][0].Column) }).ToArray(),
            ["filters"] = filters.Select(f => new { header = f.Filter.Header, column = Column(f.Column), value = f.Filter.Value, match = f.Filter.Match }).ToArray(),
            ["summary"] = true
        };
    }
}
