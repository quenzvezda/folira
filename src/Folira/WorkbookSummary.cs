using System.ComponentModel;
using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using static Folira.ReadingPackage;

namespace Folira;

public sealed class SummaryOperationsAttribute() : AllowedValuesAttribute("sum", "average", "min", "max", "count", "distinct");

public sealed class DatePartsAttribute() : AllowedValuesAttribute("day", "month", "year");

public record SummaryMeasure(
    [property: JsonPropertyName("op"), SummaryOperations] string Op,
    [property: JsonPropertyName("header")] string Header);

// summarize: questions about a whole table (how many per status, totals per month, which values a
// column has) answered in one small response instead of paging every row into the caller's
// context or writing a script. Stored values only, streamed once; nothing is recalculated.
public sealed partial class WorkbookReader
{
    internal const int MaxGroups = 100_000, MaxDistinct = 100_000, MaxProfileColumns = 100, ListedValues = 12, ListedValueCharacters = 60;

    // Header texts compare with white space collapsed (a header cell may hold a line break).
    static string HeaderText(string text) => Regex.Replace(text, @"\s+", " ").Trim();

    // The row of the first 50 that looks like a header, and its texts: the most different short texts.
    static (int Row, List<(int Column, string Text)> Texts) LikelyHeader(IEnumerable<(int Row, List<StoredCell> Cells)> rows)
    {
        (int Row, List<(int, string)> Texts) best = (0, []);
        foreach (var (row, cells) in rows)
        {
            var texts = cells.Where(c => c.ValueType == "string" && !string.IsNullOrWhiteSpace(c.Value) && c.Value!.Length <= 200).Select(c => (ReadingPackage.AddressIn(c.Address, DelimitedText.RecordLimit).Col, HeaderText(c.Value!))).ToList();
            if (texts.Select(t => t.Item2).Distinct(StringComparer.Ordinal).Count() > best.Texts.Select(t => t.Item2).Distinct(StringComparer.Ordinal).Count()) best = (row, texts);
        }
        return best;
    }

    static string Listed(IEnumerable<string> headers)
    {
        var names = headers.Take(40).Select(h => "\"" + (h.Length > 60 ? h[..60] + "..." : h) + "\"").ToList();
        return names.Count == 0 ? "none" : string.Join(", ", names) + (headers.Count() > 40 ? ", ..." : "");
    }

    // The header row holding every needed header, and the column of each.
    (int Row, Dictionary<string, int> Columns, List<(int Column, string Text)> Texts) SummaryHeader(string sheet, string[] needed, int? headerRow, CancellationToken ct)
    {
        var rows = Rows(sheet, ct, headerRow ?? 1, headerRow ?? 50).ToList();
        (int Row, Dictionary<string, int> Columns, List<(int Column, string Text)> Texts)? found = null;
        foreach (var row in rows)
        {
            var texts = row.Cells.Where(c => !string.IsNullOrWhiteSpace(c.Value)).Select(c => (Address(c.Address).Col, HeaderText(c.Value!))).ToList();
            var columns = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (string header in needed)
            {
                string text = HeaderText(header);
                var hits = texts.Where(t => t.Item2 == text).ToList();
                if (hits.Count == 0) hits = texts.Where(t => t.Item2.Equals(text, StringComparison.OrdinalIgnoreCase)).ToList();
                if (hits.Count > 1 && headerRow is not null)
                    throw new InputException($"The header \"{text}\" appears in columns {string.Join(", ", hits.Select(h => Column(h.Item1)))} of row {row.Row}; no column is chosen.", "Use another header, or read the columns as ranges.");
                if (hits.Count != 1) break;
                columns[header] = hits[0].Item1;
            }
            if (columns.Count == needed.Distinct(StringComparer.Ordinal).Count() && (found is null || needed.Length > 0 && texts.Count > found.Value.Texts.Count)) found = (row.Row, columns, texts);
            if (needed.Length == 0 && headerRow is null) { found = null; break; }
        }
        if (found is { } header1) return header1;
        var (likely, names) = LikelyHeader(rows);
        if (needed.Length == 0 && likely > 0) return (likely, [], names);
        if (likely == 0)
            throw new InputException("No header row was found in rows 1..50 of \"" + sheet + "\".", "Pass headerRow, the row that holds the column headers.");
        string[] missing = needed.Where(h => !names.Any(n => n.Text.Equals(HeaderText(h), StringComparison.OrdinalIgnoreCase))).ToArray();
        throw new InputException(missing.Length > 0 ? $"No header {Listed(missing)} in \"{sheet}\". Row {likely} has: {Listed(names.Select(n => n.Text))}."
            : $"A requested header appears more than once in row {likely} of \"{sheet}\".", "Use header texts exactly as listed, or pass headerRow when the headers are in another row.");
    }

    // One group's running results for one measure.
    sealed class Running(string op)
    {
        long numbers, dates, filled, skipped;
        decimal sum;
        decimal? minimum, maximum;
        string? first, last;
        readonly HashSet<string>? distinct = op == "distinct" ? new(StringComparer.Ordinal) : null;

        public long Skipped => skipped;

        public void Add(StoredCell? cell)
        {
            if (FilterMatch.IsBlank(cell)) return;
            filled++;
            if (distinct is not null)
            {
                if (distinct.Count < MaxDistinct) distinct.Add(cell!.Interpretation ?? cell.Value ?? cell.Image!.Part);
                return;
            }
            if (op == "count") return;
            if (FilterMatch.Number(cell!) is { } number)
            {
                numbers++;
                sum += number;
                if (minimum is null || number < minimum) minimum = number;
                if (maximum is null || number > maximum) maximum = number;
            }
            else if (op is "min" or "max" && FilterMatch.Date(cell!) is { } date)
            {
                dates++;
                if (first is null || string.CompareOrdinal(date, first) < 0) first = date;
                if (last is null || string.CompareOrdinal(date, last) > 0) last = date;
            }
            else skipped++;
        }

        public object? Result => op switch
        {
            "count" => filled,
            "distinct" => distinct!.Count,
            "sum" => Short(sum),
            "average" => numbers == 0 ? null : Short(Math.Round(sum / numbers, 6)),
            "min" => numbers >= dates ? Short(minimum) : first,
            _ => numbers >= dates ? Short(maximum) : last,
        };

        // Without the trailing zeros decimal arithmetic keeps.
        static decimal? Short(decimal? value) => value / 1.0000000000000000000000000000m;
    }

    sealed class Group(object?[] key, string[] measures)
    {
        public readonly object?[] Key = key;
        public readonly Running[] Measures = measures.Select(m => new Running(m)).ToArray();
        public long Rows;
    }

    public IEnumerable<object> Summarize(string sheet, string[] groupBy, SummaryMeasure[] measures, ColumnFilter[] filters, string dateBy, string? orderBy, int top, int? headerRow, string? fillColor, bool visibleOnly, CancellationToken ct)
    {
        if (groupBy.Length > 3 || groupBy.Concat(measures.Select(m => m?.Header)).Concat(filters.Select(f => f?.Header)).Any(h => string.IsNullOrWhiteSpace(h) || h.Length > 200) || measures.Length > 10 || filters.Length > 8)
            throw new InputException("summarize takes at most 3 groupBy headers, 10 measures and 8 filters, each naming a header of 1..200 characters.");
        foreach (var measure in measures) TextMatch.Validate(measure.Op, AllowedValueSets.Values(new SummaryOperationsAttribute()), "measure op");
        TextMatch.Validate(dateBy, AllowedValueSets.Values(new DatePartsAttribute()), "dateBy");
        if (top is < 1 or > 1000) throw new InputException("top must be 1..1000.");
        if (headerRow is < 1 or > SheetRows) throw new InputException("headerRow must be 1..1048576; omit it to detect the header in rows 1..50.");
        var tests = filters.Select(FilterMatch.Compile).ToArray();
        fillColor = FillFilter(fillColor);

        var header = SummaryHeader(sheet, groupBy.Concat(measures.Select(m => m.Header)).Concat(filters.Select(f => f.Header)).Distinct(StringComparer.Ordinal).ToArray(), headerRow, ct);
        bool profile = groupBy.Length == 0 && measures.Length == 0;
        int[] filterColumns = filters.Select(f => header.Columns[f.Header]).ToArray();
        long used = 0;
        IEnumerable<Dictionary<int, StoredCell>> Used()
        {
            // Every column: a row counts when any of its cells is filled, and a fill can be in each of them.
            foreach (var row in Rows(sheet, ct, header.Row + 1))
            {
                if (visibleOnly && IsHidden(sheet, row.Row) || row.Cells.All(FilterMatch.IsBlank)) continue;
                if (fillColor is not null && !row.Cells.Any(c => c.FillColor == fillColor)) continue;
                var cells = row.Cells.ToDictionary(c => Address(c.Address).Col);
                bool all = true;
                for (int i = 0; i < tests.Length && all; i++) all = tests[i](cells.GetValueOrDefault(filterColumns[i]));
                if (!all) continue;
                used++;
                yield return cells;
            }
        }
        var summary = new Dictionary<string, object?> { ["sheet"] = sheet, ["summary"] = true, ["headerRow"] = header.Row };
        if (profile)
        {
            var columns = Profile(Used(), header.Texts);
            summary["rows"] = used;
            summary["columns"] = columns.Count;
            if (columns.Where(c => c["filled"] is 0L).Select(c => c["header"] ?? c["column"]).ToArray() is { Length: > 0 } empty) summary["emptyColumns"] = empty;
            yield return summary;
            foreach (var column in columns.Where(c => c["filled"] is not 0L)) yield return column;
            yield break;
        }

        string[] labels = measures.Select(m => m.Op + "(" + HeaderText(m.Header) + ")").ToArray();
        int order = orderBy is null or "rows" ? -1 : orderBy == "group" ? -2 : Array.FindIndex(labels, l => l.Equals(HeaderText(orderBy), StringComparison.OrdinalIgnoreCase));
        if (order == -1 && orderBy is not (null or "rows")) throw new InputException("orderBy must be rows, group" + (labels.Length > 0 ? " or " + string.Join(", ", labels) : "") + ".");
        int[] keys = groupBy.Select(h => header.Columns[h]).ToArray(), values = measures.Select(m => header.Columns[m.Header]).ToArray();
        string[] operations = measures.Select(m => m.Op).ToArray();
        var groups = new Dictionary<string, Group>(StringComparer.Ordinal);
        var total = new Group([], operations);
        foreach (var cells in Used())
        {
            var key = keys.Select(k => GroupValue(cells.GetValueOrDefault(k), dateBy)).ToArray();
            string id = string.Join('\u001f', key.Select(k => k is null ? "" : (k is string ? "s" : "n") + Convert.ToString(k, CultureInfo.InvariantCulture)));
            if (!groups.TryGetValue(id, out var group))
            {
                if (groups.Count == MaxGroups) throw new FoliraException("selection_limit", $"groupBy makes more than {MaxGroups} groups.", "Group by a column with fewer different values, use dateBy month or year, or add filters.");
                groups[id] = group = new(key, operations);
            }
            group.Rows++;
            for (int m = 0; m < values.Length; m++)
            {
                group.Measures[m].Add(cells.GetValueOrDefault(values[m]));
                if (keys.Length > 0) total.Measures[m].Add(cells.GetValueOrDefault(values[m]));
            }
        }
        if (keys.Length == 0 && groups.Count == 0) groups[""] = new([], operations);
        var overall = keys.Length == 0 ? groups.Values.Single() : total;
        summary["rows"] = used;
        for (int m = 0; m < labels.Length; m++) summary[labels[m]] = overall.Measures[m].Result;
        var skipped = Enumerable.Range(0, labels.Length).Where(m => overall.Measures[m].Skipped > 0).ToDictionary(m => labels[m], m => overall.Measures[m].Skipped);
        // Filled cells a measure could not use, such as text in a column of amounts.
        if (skipped.Count > 0) summary["notNumeric"] = skipped;
        if (keys.Length == 0) { yield return summary; yield break; }
        summary["groups"] = groups.Count;
        if (groups.Count > top) summary["listed"] = top;
        yield return summary;
        IEnumerable<Group> sorted = order switch
        {
            -1 => groups.Values.OrderByDescending(g => g.Rows).ThenBy(g => g.Key, KeyOrder.Instance),
            -2 => groups.Values.OrderBy(g => g.Key, KeyOrder.Instance),
            _ => groups.Values.OrderByDescending(g => g.Measures[order].Result, ResultOrder.Instance).ThenBy(g => g.Key, KeyOrder.Instance),
        };
        foreach (var group in sorted.Take(top))
        {
            var item = new Dictionary<string, object?>
            {
                ["group"] = groupBy.Select((h, i) => (Name: HeaderText(h), Value: group.Key[i])).ToDictionary(p => p.Name, p => p.Value),
                ["rows"] = group.Rows
            };
            for (int m = 0; m < labels.Length; m++) item[labels[m]] = group.Measures[m].Result;
            yield return item;
        }
    }

    static object? GroupValue(StoredCell? cell, string dateBy)
    {
        if (FilterMatch.IsBlank(cell)) return null;
        if (FilterMatch.Date(cell!) is { } date) return date[..(dateBy == "year" ? 4 : dateBy == "month" ? 7 : 10)];
        if (cell!.Image is { } image) return image.Part;
        if (cell.ValueType == "number" && cell.Interpretation is null && FilterMatch.Number(cell) is { } number) return number;
        string text = cell.Interpretation ?? cell.Value!;
        return text.Length > 200 ? text[..200] + "..." : text;
    }

    // Numbers before texts, blank last.
    sealed class KeyOrder : IComparer<object?[]>
    {
        public static readonly KeyOrder Instance = new();
        public int Compare(object?[]? x, object?[]? y)
        {
            for (int i = 0; i < x!.Length; i++)
                if (ResultOrder.Compare(x[i], y![i], nullLast: true) is not 0 and var order) return order;
            return 0;
        }
    }

    sealed class ResultOrder : IComparer<object?>
    {
        public static readonly ResultOrder Instance = new();
        public int Compare(object? x, object? y) => Compare(x, y, nullLast: false);
        public static int Compare(object? x, object? y, bool nullLast)
        {
            if (x is null || y is null) return x is null && y is null ? 0 : (x is null) == nullLast ? 1 : -1;
            if (x is string a && y is string b) return string.CompareOrdinal(a, b);
            if (x is string || y is string) return x is string ? 1 : -1;
            return Convert.ToDecimal(x, CultureInfo.InvariantCulture).CompareTo(Convert.ToDecimal(y, CultureInfo.InvariantCulture));
        }
    }

    sealed class ColumnFacts
    {
        public readonly Dictionary<string, long> Values = new(StringComparer.Ordinal);
        public readonly Dictionary<string, long> Types = new(StringComparer.Ordinal);
        public readonly Running Min = new("min"), Max = new("max"), Sum = new("sum");
        public long Filled;
        public int Longest;
    }

    // What each column holds: filled cells, type, how many different values and, when they are few
    // and short, each value with its count; the range of numbers and dates.
    List<Dictionary<string, object?>> Profile(IEnumerable<Dictionary<int, StoredCell>> rows, List<(int Column, string Text)> headers)
    {
        var facts = new SortedDictionary<int, ColumnFacts>();
        foreach (var (column, _) in headers.Take(MaxProfileColumns)) facts[column] = new();
        foreach (var cells in rows)
            foreach (var (column, cell) in cells)
            {
                if (FilterMatch.IsBlank(cell)) continue;
                if (!facts.TryGetValue(column, out var fact))
                {
                    if (facts.Count >= MaxProfileColumns) continue;
                    facts[column] = fact = new();
                }
                fact.Filled++;
                string type = cell.Image is not null ? "image" : FilterMatch.Date(cell, text: false) is not null ? "date" : cell.ValueType == "string" ? "text" : cell.Interpretation is not null ? "time" : cell.ValueType;
                fact.Types[type] = fact.Types.GetValueOrDefault(type) + 1;
                string value = cell.Interpretation ?? cell.Value ?? cell.Image!.Part;
                fact.Longest = Math.Max(fact.Longest, value.Length);
                if (fact.Values.Count < MaxDistinct || fact.Values.ContainsKey(value)) fact.Values[value] = fact.Values.GetValueOrDefault(value) + 1;
                if (type is "number" or "date") { fact.Min.Add(cell); fact.Max.Add(cell); }
                if (type == "number") fact.Sum.Add(cell);
            }
        var names = headers.ToDictionary(h => h.Column, h => h.Text);
        return facts.Select(pair =>
        {
            var (column, fact) = (pair.Key, pair.Value);
            var item = new Dictionary<string, object?> { ["column"] = Column(column), ["header"] = names.GetValueOrDefault(column), ["filled"] = fact.Filled };
            if (fact.Filled == 0) return item;
            item["type"] = fact.Types.Count == 1 ? fact.Types.Keys.Single() : fact.Types.OrderByDescending(t => t.Value).ToDictionary(t => t.Key, t => t.Value);
            item["distinct"] = fact.Values.Count < MaxDistinct ? fact.Values.Count : MaxDistinct + "+";
            // Values are listed when they repeat, as a status does; a column of names is not a list of choices.
            if (fact.Values.Count <= ListedValues && (fact.Values.Count <= 3 || fact.Values.Count * 2 <= fact.Filled) && !fact.Types.ContainsKey("image") && fact.Longest <= ListedValueCharacters) item["values"] = fact.Values.OrderByDescending(v => v.Value).ToDictionary(v => v.Key, v => v.Value);
            else if (fact.Types.ContainsKey("number") || fact.Types.ContainsKey("date"))
            {
                item["min"] = fact.Min.Result;
                item["max"] = fact.Max.Result;
            }
            if (fact.Types.ContainsKey("number")) item["sum"] = fact.Sum.Result;
            return item;
        }).ToList();
    }
}

public partial class Tools
{
    [McpServerTool(Name = "summarize", Title = "Summarize a table",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Answer questions about a whole table without reading its rows: counts, sums, averages, min, max or distinct "
        + "values, per groupBy headers, after filters. With only path (and sheet): what each column holds, with its "
        + "values and counts when they are few. Header row detected. Workbooks, .csv, tables of HTML files.")]
    public Task<CallToolResult> Summarize(string path, string? sheet = null,
        string[]? groupBy = null, SummaryMeasure[]? measures = null, ColumnFilter[]? filters = null,
        [DateParts, Description("How groupBy groups dates.")] string dateBy = "day",
        [Description("rows (default), group, or a measure such as sum(Amount); largest first.")] string? orderBy = null,
        [Description("Most groups listed.")] int top = 50, int? headerRow = null, string? fillColor = null, bool visibleOnly = false,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            WorkbookOnly(path, "summarize", "Use inspect, read or search for a Word document.");
            string target = IsHtml(path) ? ReadFormats.HtmlTables(path) : ReadFormats.Describe(ReadFormat.Workbook, path);
            CheckCsv(path, target, csv);
            if (ReadFormats.IsDelimited(path) || IsHtml(path))
                ReadFormats.Refuse(target + ": its rows have no fills and are never hidden", "Omit fillColor and visibleOnly; filter on values with filters.", ("fillColor", fillColor is not null), ("visibleOnly", visibleOnly));
            return () => ReadPage(path, expectedRevision, continuation, pageSize, new
            {
                operation = "summarize",
                sheet,
                groupBy,
                measures,
                filters,
                dateBy,
                orderBy,
                top,
                headerRow,
                fillColor,
                visibleOnly,
                csv
            }, cancellationToken, p => WorkbookItems(p, csv, cancellationToken, w => w.Summarize(w.SheetOrOnly(sheet), groupBy ?? [], measures ?? [], filters ?? [], dateBy, orderBy, top, headerRow, fillColor, visibleOnly, cancellationToken)),
                metadata: p => DelimitedText.NulMetadata(p, csv, cancellationToken), sheets: true);
        }, () => true);
}
