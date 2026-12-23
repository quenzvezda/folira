using System.Globalization;
using static Folira.ReadingPackage;

namespace Folira;

// compare mode=rows and workbook_changes: which rows of a sheet are new, gone or changed between
// two versions, wherever they moved. Columns are paired by header text. Rows are paired by the
// key column the caller names; without one (many trackers have an empty or repeated ID column) by
// their contents: identical rows first, then the most similar ones, where a value counts more the
// longer and the rarer it is. A pairing that another row would fit about as well is marked
// uncertain, and a row that resembles nothing is new or gone; nothing is paired by position alone.
public static class RowCompare
{
    const int HeaderRows = 50, HeaderText = 60, HeaderCandidates = 5;
    const double MinSimilarity = 0.35, SureSimilarity = 0.5, SureMargin = 0.05;
    // Rows sharing one common value (a status) are no candidates for it in large sheets.
    const int CommonValueRows = 200, SmallSheetRows = 400, CandidatesPerRow = 20;
    // Texts from this length are compared word by word; unrelated texts of one column still share
    // about this fraction of their words.
    const int EditedText = 20;
    const double UnrelatedWords = 0.3;
    const int ShownCharacters = 400, ShownCharactersWide = 100, WideColumns = 50, ContextColumns = 3, ContextCharacters = 80;

    sealed record Column(string Name, int Old, int New);

    // One body row on the paired columns: Values[k] is the signature of its cell in column k ("" = blank).
    sealed class Line(VersionRow row, int index, Dictionary<int, VersionCell> cells, string[] values)
    {
        public readonly VersionRow Row = row;
        public readonly int Index = index;
        public readonly Dictionary<int, VersionCell> Cells = cells;
        public readonly string[] Values = values;
        public double Weight;
    }

    sealed record Pair(Line Old, Line New, double Similarity, bool Uncertain);

    public static void Validate(string[]? sheets, string? keyHeader, int? headerRow)
    {
        if (sheets is not null && (sheets.Length is < 1 or > 16 || sheets.Any(s => string.IsNullOrWhiteSpace(s) || s.Length > 128)))
            throw new InputException("sheets: 1..16 worksheet names, or omit it for every worksheet.");
        if (keyHeader is not null && (string.IsNullOrWhiteSpace(keyHeader) || keyHeader.Length > 128))
            throw new InputException("keyHeader must be a header text of 1..128 characters; omit it to match rows by their contents.");
        if (headerRow is < 1 or > SheetRows)
            throw new InputException("headerRow must be 1..1048576; omit it to detect the header in the first 50 rows.");
    }

    public static IEnumerable<object> Compare(WorkbookVersion old, WorkbookVersion now, string[]? sheets, string? keyHeader, int? headerRow, CancellationToken ct)
    {
        Validate(sheets, keyHeader, headerRow);
        var names = now.Sheets.Select(s => s.Name).Concat(old.Sheets.Select(s => s.Name)).Distinct(StringComparer.Ordinal).Where(n => sheets is null || sheets.Contains(n)).ToArray();
        if (sheets?.FirstOrDefault(s => !names.Contains(s)) is { } missing)
            throw new FoliraException("sheet_not_found", $"Worksheet \"{missing}\" is in neither version.", "Use worksheet names that inspect lists, or omit sheets.");
        var output = new List<object>();
        bool keyFound = keyHeader is null;
        foreach (string name in names)
        {
            ct.ThrowIfCancellationRequested();
            var a = old.Sheets.FirstOrDefault(s => s.Name == name);
            var b = now.Sheets.FirstOrDefault(s => s.Name == name);
            if (a is null || b is null)
            {
                output.Add(new Dictionary<string, object?> { ["sheet"] = name, ["summary"] = true, ["status"] = a is null ? "added" : "removed", ["storedRows"] = (a ?? b)!.Rows.Length });
                continue;
            }
            keyFound |= CompareSheet(a, b, keyHeader, headerRow, output, ct);
        }
        if (!keyFound)
            throw new InputException($"No compared worksheet has the header \"{keyHeader}\" in both versions.", "Use a header text exactly as read shows it (with headerRow if it is not detected), or omit keyHeader to match rows by their contents.");
        return output;
    }

    // Adds the items of one worksheet; false when keyHeader is not a header of both versions.
    static bool CompareSheet(VersionSheet a, VersionSheet b, string? keyHeader, int? headerRow, List<object> output, CancellationToken ct)
    {
        var (headerA, headerB) = headerRow is int fixedRow ? (fixedRow, fixedRow) : Headers(a, b);
        var columns = Columns(a, b, headerA, headerB, out var added, out var removed);
        var oldLines = Lines(a, headerA, columns.Select(c => c.Old).ToArray());
        var newLines = Lines(b, headerB, columns.Select(c => c.New).ToArray());
        int key = keyHeader is null ? -1 : columns.FindIndex(c => c.Name == keyHeader.Trim());
        var weights = new Weights(oldLines, newLines);
        var pairs = key < 0 ? MatchContents(oldLines, newLines, weights, ct) : MatchKeys(oldLines, newLines, key, weights, ct);

        int limit = Math.Max(columns.Count, added.Count) > WideColumns ? ShownCharactersWide : ShownCharacters;
        int[] context = Context(newLines, columns, key);
        var byNew = pairs.ToDictionary(p => p.New);
        var pairedOld = pairs.Select(p => p.Old).ToHashSet();
        var changedCells = new Dictionary<string, int>(StringComparer.Ordinal);
        int changed = 0, uncertain = 0, nowHidden = 0, nowVisible = 0;
        var items = new List<object>();
        if (AboveHeader(a, b, headerA, headerB) is { Count: > 0 } above)
            foreach (var part in above.Chunk(100))
                items.Add(new Dictionary<string, object?> { ["sheet"] = b.Name, ["change"] = "aboveHeader", ["cells"] = part.ToDictionary(c => c.Address, c => Cells(c.Old, c.New, limit)) });
        foreach (var line in newLines)
        {
            if (!byNew.TryGetValue(line, out var pair))
            {
                items.Add(Whole(b.Name, "added", line.Row, NewNames(columns, added), limit));
                continue;
            }
            if (ChangedRow(b.Name, pair, columns, context, limit) is not { } item) continue;
            changed++;
            if (pair.Uncertain) uncertain++;
            if (line.Row.Hidden && !pair.Old.Row.Hidden) nowHidden++;
            if (!line.Row.Hidden && pair.Old.Row.Hidden) nowVisible++;
            for (int k = 0; k < columns.Count; k++)
                if (pair.Old.Values[k] != line.Values[k]) changedCells[columns[k].Name] = changedCells.GetValueOrDefault(columns[k].Name) + 1;
            items.Add(item);
        }
        var gone = oldLines.Where(l => !pairedOld.Contains(l)).ToArray();
        items.AddRange(gone.Select(l => Whole(b.Name, "removed", l.Row, OldNames(columns, removed), limit)));

        bool same = items.Count == 0 && added.Count == 0 && removed.Count == 0 && a.State == b.State;
        var summary = new Dictionary<string, object?> { ["sheet"] = b.Name, ["summary"] = true, ["status"] = same ? "unchanged" : "changed" };
        if (a.State != b.State) summary["state"] = new { old = a.State, @new = b.State };
        if (headerB > 0) summary["headerRow"] = headerA == headerB ? headerB : new { old = headerA, @new = headerB };
        summary["matchedBy"] = key < 0 ? "contents" : "key";
        summary["rows"] = new { old = oldLines.Count, @new = newLines.Count, unchanged = pairs.Count - changed, changed, added = newLines.Count - pairs.Count, removed = gone.Length };
        if (uncertain > 0) summary["uncertain"] = uncertain;
        if (nowHidden > 0) summary["nowHidden"] = nowHidden;
        if (nowVisible > 0) summary["nowVisible"] = nowVisible;
        if (changedCells.Count > 0) summary["changedCells"] = changedCells.OrderByDescending(c => c.Value).ToDictionary(c => c.Key, c => c.Value);
        if (added.Count > 0) summary["columnsAdded"] = added.Values.ToArray();
        if (removed.Count > 0) summary["columnsRemoved"] = removed.Values.ToArray();
        output.Add(summary);
        output.AddRange(items);
        return key >= 0;
    }

    // The header rows of both versions: among the rows with the most different short texts, the
    // two that share the most of them; 0 when neither version has such a row.
    static (int Old, int New) Headers(VersionSheet a, VersionSheet b)
    {
        static List<(int Row, HashSet<string> Texts)> Candidates(VersionSheet sheet) => sheet.Rows.TakeWhile(r => r.Row <= HeaderRows)
            .Select(r => (r.Row, Texts: r.Cells.Where(c => c.Kind == 's' && c.Text.Length <= HeaderText).Select(c => c.Text.Trim()).ToHashSet(StringComparer.Ordinal)))
            .Where(r => r.Texts.Count >= 2).OrderByDescending(r => r.Texts.Count).ThenBy(r => r.Row).Take(HeaderCandidates).ToList();
        var (left, right) = (Candidates(a), Candidates(b));
        var best = (from x in left from y in right let shared = x.Texts.Count(y.Texts.Contains) where shared >= 2 orderby shared descending, x.Row + y.Row select (x.Row, y.Row)).FirstOrDefault();
        return best;
    }

    static List<Column> Columns(VersionSheet a, VersionSheet b, int headerA, int headerB, out SortedDictionary<int, string> added, out SortedDictionary<int, string> removed)
    {
        // Every column with a body or header cell, by its header text; a repeated text is
        // numbered, a column without one is named by its letter in brackets.
        static Dictionary<string, int> Named(VersionSheet sheet, int header)
        {
            var texts = sheet.Rows.FirstOrDefault(r => r.Row == header)?.Cells.Where(c => c.Signature.Length > 0).ToDictionary(c => c.Column, c => c.Text.Trim()) ?? [];
            var names = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (int column in sheet.Rows.Where(r => r.Row >= header).SelectMany(r => r.Cells).Select(c => c.Column).Distinct().Order())
            {
                string name = texts.TryGetValue(column, out var text) ? text.Length > 128 ? text[..128] : text : "[" + ReadingPackage.Column(column) + "]";
                string unique = name;
                for (int n = 2; !names.TryAdd(unique, column); n++) unique = name + " (" + n.ToString(CultureInfo.InvariantCulture) + ")";
            }
            return names;
        }
        var (left, right) = (Named(a, headerA), Named(b, headerB));
        // A column without a header text on one side only is still that column, blank before or
        // after, unless its letter has a header on the other side.
        var blank = new List<Column>();
        foreach (var (own, other) in new[] { (right, left), (left, right) })
            foreach (var (name, column) in own.Where(c => c.Key == "[" + ReadingPackage.Column(c.Value) + "]" && !other.ContainsKey(c.Key) && !other.ContainsValue(c.Value)).ToArray())
            {
                blank.Add(new(name, column, column));
                own.Remove(name);
            }
        added = new(right.Where(c => !left.ContainsKey(c.Key)).ToDictionary(c => c.Value, c => c.Key));
        removed = new(left.Where(c => !right.ContainsKey(c.Key)).ToDictionary(c => c.Value, c => c.Key));
        return right.Where(c => left.ContainsKey(c.Key)).Select(c => new Column(c.Key, left[c.Key], c.Value)).Concat(blank).OrderBy(c => c.New).ToList();
    }

    static List<Line> Lines(VersionSheet sheet, int header, int[] columns)
    {
        var lines = new List<Line>();
        foreach (var row in sheet.Rows)
        {
            // A row with fills only holds nothing to recognise it by.
            if (row.Row <= header || row.Cells.All(c => c.Kind == '-')) continue;
            var cells = row.Cells.ToDictionary(c => c.Column);
            lines.Add(new(row, lines.Count, cells, columns.Select(c => cells.TryGetValue(c, out var cell) ? cell.Signature : "").ToArray()));
        }
        return lines;
    }

    // How much sharing a value says about two rows being the same one: more for a longer value and
    // for one that few rows of either version have in that column.
    sealed class Weights
    {
        readonly Dictionary<(int, string), double> weights = [];

        public Weights(List<Line> old, List<Line> now)
        {
            var lines = old.Concat(now).ToList();
            foreach (var line in lines)
                for (int k = 0; k < line.Values.Length; k++)
                    if (line.Values[k].Length > 0) weights[(k, line.Values[k])] = weights.GetValueOrDefault((k, line.Values[k])) + 1;
            foreach (var value in weights.Keys.ToArray())
                weights[value] = Math.Sqrt(Math.Min(value.Item2.Length, 200)) * Math.Log(1 + lines.Count / weights[value]);
            foreach (var line in lines)
                for (int k = 0; k < line.Values.Length; k++)
                    if (line.Values[k].Length > 0) line.Weight += Of(k, line.Values[k]);
        }

        public double Of(int column, string value) => weights[(column, value)];
    }

    static List<Pair> MatchKeys(List<Line> old, List<Line> now, int key, Weights weights, CancellationToken ct)
    {
        static string Key(Line line, int key) => line.Values[key] is { Length: > 0 } value ? value[0] + value[1..].Trim() : "";
        var groups = now.ToLookup(l => Key(l, key), StringComparer.Ordinal);
        var pairs = new List<Pair>();
        foreach (var group in old.GroupBy(l => Key(l, key), StringComparer.Ordinal))
        {
            var (left, right) = (group.ToList(), groups[group.Key].ToList());
            if (right.Count == 0) continue;
            // A repeated or blank key does not say which row is which; contents decide among its rows.
            if (group.Key.Length > 0 && left.Count == 1 && right.Count == 1) pairs.Add(new(left[0], right[0], 1, false));
            else pairs.AddRange(MatchContents(left, right, weights, ct));
        }
        return pairs;
    }

    static List<Pair> MatchContents(List<Line> old, List<Line> now, Weights weights, CancellationToken ct)
    {
        var pairs = new List<Pair>();
        // Identical rows, in their order.
        var same = now.GroupBy(l => string.Join('\u001f', l.Values), StringComparer.Ordinal).ToDictionary(g => g.Key, g => new Queue<Line>(g), StringComparer.Ordinal);
        var left = new List<Line>();
        foreach (var line in old)
            if (same.TryGetValue(string.Join('\u001f', line.Values), out var queue) && queue.TryDequeue(out var twin)) pairs.Add(new(line, twin, 1, false));
            else left.Add(line);
        var taken = pairs.Select(p => p.New).ToHashSet();
        var right = now.Where(l => !taken.Contains(l)).ToList();
        if (left.Count == 0 || right.Count == 0) return pairs;

        bool small = Math.Max(left.Count, right.Count) <= SmallSheetRows;
        var index = new Dictionary<(int, string), List<Line>>();
        foreach (var line in right)
            for (int k = 0; k < line.Values.Length; k++)
                if (line.Values[k].Length > 0)
                {
                    if (!index.TryGetValue((k, line.Values[k]), out var list)) index[(k, line.Values[k])] = list = [];
                    list.Add(line);
                }
        // Equal values count in full; an edited text counts by the words it kept.
        var words = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        HashSet<string> Words(string text)
        {
            if (!words.TryGetValue(text, out var set))
                words[text] = set = text[1..].Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Take(500).Select(w => w.ToLowerInvariant()).ToHashSet(StringComparer.Ordinal);
            return set;
        }
        double Shared(Line x, Line y)
        {
            double sum = 0;
            for (int k = 0; k < x.Values.Length; k++)
            {
                string a = x.Values[k], b = y.Values[k];
                if (a.Length == 0 || b.Length == 0) continue;
                if (a == b) sum += weights.Of(k, a);
                else if (a[0] == 's' && b[0] == 's' && Math.Min(a.Length, b.Length) >= EditedText)
                {
                    var (first, second) = (Words(a), Words(b));
                    double kept = 2.0 * first.Count(second.Contains) / (first.Count + second.Count);
                    sum += Math.Max(0, (kept - UnrelatedWords) / (1 - UnrelatedWords)) * Math.Min(weights.Of(k, a), weights.Of(k, b));
                }
            }
            return sum;
        }
        var candidates = new List<(double Similarity, int Distance, Line Old, Line New)>();
        foreach (var line in left)
        {
            ct.ThrowIfCancellationRequested();
            var shared = new Dictionary<Line, double>();
            for (int k = 0; k < line.Values.Length; k++)
                if (line.Values[k].Length > 0 && index.TryGetValue((k, line.Values[k]), out var others) && (small || others.Count <= CommonValueRows))
                {
                    double weight = weights.Of(k, line.Values[k]);
                    foreach (var other in others) shared[other] = shared.GetValueOrDefault(other) + weight;
                }
            foreach (var other in shared.OrderByDescending(s => s.Value / (line.Weight + s.Key.Weight)).ThenBy(s => Math.Abs(s.Key.Index - line.Index)).Take(CandidatesPerRow))
            {
                double similarity = 2 * Shared(line, other.Key) / (line.Weight + other.Key.Weight);
                if (similarity >= MinSimilarity) candidates.Add((similarity, Math.Abs(other.Key.Index - line.Index), line, other.Key));
            }
        }
        candidates.Sort((x, y) => y.Similarity != x.Similarity ? y.Similarity.CompareTo(x.Similarity) : x.Distance != y.Distance ? x.Distance.CompareTo(y.Distance) : x.Old.Index.CompareTo(y.Old.Index));
        var used = new HashSet<Line>();
        for (int i = 0; i < candidates.Count; i++)
        {
            var (similarity, _, x, y) = candidates[i];
            if (used.Contains(x) || used.Contains(y)) continue;
            bool rival = false;
            for (int j = i + 1; j < candidates.Count && !rival && candidates[j].Similarity >= similarity - SureMargin; j++)
                rival = candidates[j].Old == x && !used.Contains(candidates[j].New) || candidates[j].New == y && !used.Contains(candidates[j].Old);
            used.Add(x);
            used.Add(y);
            pairs.Add(new(x, y, similarity, rival || similarity < SureSimilarity));
        }
        return pairs;
    }

    // The columns that tell rows apart, best first: many different short values, dates last. A changed
    // row shows the key and the first few of them that did not change.
    static int[] Context(List<Line> lines, List<Column> columns, int key)
    {
        var chosen = Enumerable.Range(0, columns.Count).Where(k => k != key).Select(k =>
        {
            var values = lines.Select(l => l.Values[k]).Where(v => v.Length > 0 && v[0] is 's' or 'n' or 'd').ToArray();
            double different = values.Length == 0 ? 0 : (double)values.Distinct(StringComparer.Ordinal).Count() / Math.Max(1, lines.Count);
            return (Column: k, Score: different * (values.Length == 0 ? 0 : values[0][0] == 'd' ? 0.1 : values.Average(v => v.Length) <= ContextCharacters ? 1 : 0.5));
        }).Where(c => c.Score > 0).OrderByDescending(c => c.Score).ThenBy(c => c.Column).Select(c => c.Column);
        return key < 0 ? chosen.ToArray() : [key, .. chosen];
    }

    static Dictionary<string, object?>? ChangedRow(string sheet, Pair pair, List<Column> columns, int[] context, int limit)
    {
        var cells = new Dictionary<string, object?>(StringComparer.Ordinal);
        var fills = new List<(int Column, string? Old, string? New)>();
        for (int k = 0; k < columns.Count; k++)
        {
            VersionCell? x = pair.Old.Cells.TryGetValue(columns[k].Old, out var left) ? left : null, y = pair.New.Cells.TryGetValue(columns[k].New, out var right) ? right : null;
            if (pair.Old.Values[k] != pair.New.Values[k]) cells[columns[k].Name] = Cells(x, y, limit);
            if (x?.Fill != y?.Fill) fills.Add((columns[k].New, x?.Fill, y?.Fill));
        }
        var (old, now) = (pair.Old.Row, pair.New.Row);
        if (cells.Count == 0 && fills.Count == 0 && old.Hidden == now.Hidden) return null;
        var item = new Dictionary<string, object?> { ["sheet"] = sheet, ["change"] = "changed", ["row"] = now.Row };
        if (old.Row != now.Row) item["oldRow"] = old.Row;
        if (pair.Uncertain) item["uncertain"] = true;
        var known = context.Where(k => pair.New.Values[k].Length > 0 && !cells.ContainsKey(columns[k].Name)).Take(ContextColumns)
            .ToDictionary(k => columns[k].Name, k => Value(pair.New.Cells[columns[k].New], 0, ContextCharacters).Shown, StringComparer.Ordinal);
        if (known.Count > 0) item["context"] = known;
        if (cells.Count > 0) item["cells"] = cells;
        if (fills.Count > 0) item["fills"] = FillChanges(fills);
        if (old.Hidden != now.Hidden) item["hidden"] = new { old = old.Hidden, @new = now.Hidden };
        return item;
    }

    // Neighbouring columns (letters of the newer version) with the same change of fill as one entry.
    static Dictionary<string, object> FillChanges(List<(int Column, string? Old, string? New)> fills)
    {
        var result = new Dictionary<string, object>(StringComparer.Ordinal);
        for (int i = 0; i < fills.Count;)
        {
            int j = i;
            while (j + 1 < fills.Count && fills[j + 1].Column == fills[j].Column + 1 && (fills[j + 1].Old, fills[j + 1].New) == (fills[i].Old, fills[i].New)) j++;
            string first = ReadingPackage.Column(fills[i].Column);
            result[i == j ? first : first + ":" + ReadingPackage.Column(fills[j].Column)] = new { old = fills[i].Old, @new = fills[i].New };
            i = j + 1;
        }
        return result;
    }

    static SortedDictionary<int, string> NewNames(List<Column> columns, SortedDictionary<int, string> added) => Names(columns.Select(c => (c.New, c.Name)), added);
    static SortedDictionary<int, string> OldNames(List<Column> columns, SortedDictionary<int, string> removed) => Names(columns.Select(c => (c.Old, c.Name)), removed);
    static SortedDictionary<int, string> Names(IEnumerable<(int Column, string Name)> shared, SortedDictionary<int, string> own)
    {
        var names = new SortedDictionary<int, string>(own);
        foreach (var (column, name) in shared) names[column] = name;
        return names;
    }

    static Dictionary<string, object?> Whole(string sheet, string change, VersionRow row, SortedDictionary<int, string> names, int limit)
    {
        var item = new Dictionary<string, object?> { ["sheet"] = sheet, ["change"] = change, [change == "added" ? "row" : "oldRow"] = row.Row };
        if (row.Hidden) item["hidden"] = true;
        var values = new Dictionary<string, object?>(StringComparer.Ordinal);
        var clipped = new List<string>();
        foreach (var cell in row.Cells.Where(c => c.Kind != '-'))
        {
            var (shown, cut) = Value(cell, 0, limit);
            values[names[cell.Column]] = shown;
            if (cut) clipped.Add(names[cell.Column]);
        }
        item["values"] = values;
        if (clipped.Count > 0) item["clipped"] = clipped;
        if (WorkbookReader.FillRuns(row.Cells.Where(c => c.Fill is not null).Select(c => (c.Column, c.Fill))) is { } fills) item["fills"] = fills;
        return item;
    }

    // The old and new value of one cell. Long texts are cut to the part around their first
    // difference, and the cut is stated with both lengths.
    static Dictionary<string, object?> Cells(VersionCell? old, VersionCell? now, int limit)
    {
        int start = 0;
        if (old is { Kind: 's' } x && now is { Kind: 's' } y && Math.Max(x.Text.Length, y.Text.Length) > limit)
        {
            int same = 0;
            while (same < x.Text.Length && same < y.Text.Length && x.Text[same] == y.Text[same]) same++;
            start = Math.Max(0, same - limit / 4);
        }
        var (left, cutLeft) = Value(old, start, limit);
        var (right, cutRight) = Value(now, start, limit);
        var cell = new Dictionary<string, object?> { ["old"] = left, ["new"] = right };
        if (cutLeft || cutRight) cell["clipped"] = new { from = start, oldLength = old?.Text.Length ?? 0, newLength = now?.Text.Length ?? 0 };
        return cell;
    }

    static (object? Shown, bool Cut) Value(VersionCell? cell, int start, int limit)
    {
        if (cell is not { } c || c.Kind == '-') return (null, false);
        switch (c.Kind)
        {
            case 'n': return (double.TryParse(c.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) && n.ToString("R", CultureInfo.InvariantCulture) == c.Text ? n : c.Text, false);
            case 'b': return (c.Text == "true", false);
            case 'e': return (new Dictionary<string, string> { ["error"] = c.Text }, false);
            case 'i':
                string[] parts = c.Text.Split(':', 3);
                return (new Dictionary<string, object> { ["image"] = parts[2], ["bytes"] = long.Parse(parts[0], CultureInfo.InvariantCulture) }, false);
        }
        if (start == 0 && c.Text.Length <= limit) return (c.Text, false);
        int from = Math.Min(start, c.Text.Length), to = Math.Min(c.Text.Length, from + limit);
        if (from > 0 && from < c.Text.Length && char.IsLowSurrogate(c.Text[from])) from--;
        if (to < c.Text.Length && char.IsLowSurrogate(c.Text[to])) to--;
        return ((from > 0 ? "..." : "") + c.Text[from..to] + (to < c.Text.Length ? "..." : ""), true);
    }

    // Titles, totals and legends above the header: compared cell by cell, counted from the header up.
    static List<(string Address, VersionCell? Old, VersionCell? New)> AboveHeader(VersionSheet a, VersionSheet b, int headerA, int headerB)
    {
        static Dictionary<(int, int), VersionCell> Block(VersionSheet sheet, int header)
            => sheet.Rows.TakeWhile(r => r.Row < header).SelectMany(r => r.Cells.Where(c => c.Kind != '-').Select(c => (Key: (r.Row - header, c.Column), Cell: c))).ToDictionary(c => c.Key, c => c.Cell);
        var (left, right) = (Block(a, headerA), Block(b, headerB));
        return left.Keys.Union(right.Keys).Order().Select(k => (Key: k, Old: left.TryGetValue(k, out var x) ? x : (VersionCell?)null, New: right.TryGetValue(k, out var y) ? y : (VersionCell?)null))
            .Where(c => c.Old?.Signature != c.New?.Signature)
            .Select(c => (headerB + c.Key.Item1 > 0 ? ReadingPackage.Column(c.Key.Item2) + (headerB + c.Key.Item1) : "old " + ReadingPackage.Column(c.Key.Item2) + (headerA + c.Key.Item1), c.Old, c.New)).ToList();
    }
}
