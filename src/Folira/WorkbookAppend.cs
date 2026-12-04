using ModelContextProtocol;
using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// append_rows: records keyed by header name are written below the last used row of a
// header block, or below an Excel table whose ref and autofilter are extended. The write
// uses the targeted-edit preservation rule and refusals of edit_workbook.
public static partial class PackageWriter
{
    public const int MaxAppendRows = 1000;
    public const int MaxAppendCells = 10_000;

    static FoliraException AppendError(string code, string message, string hint = "Inspect the sheet with read_ranges or find_rows and correct the request; nothing was written.")
        => new(code, message, hint);

    sealed record AppendColumn(int Column, string Header);

    sealed record AppendTarget(string Part, int HeaderRow, int FirstColumn, int LastColumn, int LastRow, Dictionary<string, AppendColumn> Keys,
        Dictionary<int, string> Headers, Dictionary<int, StoredCell> Previous, string? Table);

    static (string Kind, string? Text, double? Number, bool? Boolean, string? Formula) AppendValue(string header, JsonElement value)
    {
        switch (value.ValueKind)
        {
            case JsonValueKind.Null:
            case JsonValueKind.Undefined:
                return ("blank", null, null, null, null);
            case JsonValueKind.String:
                string text = value.GetString()!;
                Text(text);
                Require(text.Length <= 32767, "Excel cell text max32767 characters (" + header + ")");
                return ("text", text, null, null, null);
            case JsonValueKind.Number:
                double number = value.GetDouble();
                Require(double.IsFinite(number), "Finite numbers required (" + header + ")");
                return ("number", null, number, null, null);
            case JsonValueKind.True:
            case JsonValueKind.False:
                return ("boolean", null, null, value.GetBoolean(), null);
            case JsonValueKind.Object when value.EnumerateObject().Count() == 1 && value.TryGetProperty("formula", out var formula) && formula.ValueKind == JsonValueKind.String:
                string expression = formula.GetString()!;
                if (expression.StartsWith('='))
                    expression = expression[1..];
                Text(expression);
                Require(expression.Length is > 0 and <= 8192 && !expression.StartsWith('='), "Formula requires an expression with at most one optional leading equals (" + header + ")");
                return ("formula", null, null, null, expression);
            default:
                throw new InputException("Record values must be a string, number, boolean, null or {\"formula\": \"...\"} (" + header + ")");
        }
    }

    // Header detection follows find_rows: an explicit headerRow, or the single row among
    // rows 1..50 holding every requested header under headerMatch.
    static AppendTarget LocateAppend(Dictionary<string, byte[]> parts, string source, string sheet, string[] keys, int? headerRow, string headerMatch, int count, CancellationToken ct)
    {
        using var reader = new WorkbookReader(source);
        var info = reader.Sheets.SingleOrDefault(s => s.Name == sheet) ?? throw new FoliraException("sheet_not_found", "The selected worksheet does not exist or is not a supported worksheet.", "Inspect workbook sheets and use a returned worksheet name.");
        var comparer = TextMatch.Comparer(headerMatch);
        string Key(string text) => TextMatch.Normalize(text, headerMatch);
        var candidates = new List<(int Row, Dictionary<string, List<(int Column, string Stored)>> Map, Dictionary<int, string> Texts)>();
        foreach (var row in reader.Rows(sheet, ct, headerRow ?? 1, headerRow ?? 50))
        {
            var map = new Dictionary<string, List<(int, string)>>(comparer);
            var texts = new Dictionary<int, string>();
            foreach (var cell in row.Cells.Where(c => !string.IsNullOrEmpty(c.Value)))
            {
                int column = ReadingPackage.Address(cell.Address).Col;
                texts[column] = cell.Value!;
                if (!map.TryGetValue(Key(cell.Value!), out var list))
                    map[Key(cell.Value!)] = list = [];
                list.Add((column, cell.Value!));
            }
            if (keys.Any(map.ContainsKey))
                candidates.Add((row.Row, map, texts));
        }
        var full = candidates.Where(c => keys.All(c.Map.ContainsKey)).ToArray();
        if (full.Length == 0)
        {
            if (candidates.Count == 1)
            {
                var only = candidates[0];
                string[] unknown = keys.Where(k => !only.Map.ContainsKey(k)).ToArray();
                throw AppendError("unknown_header", $"Header row {only.Row} has no column for: {string.Join(", ", unknown.Select(u => "'" + u + "'"))}. Valid headers: {string.Join(", ", only.Texts.OrderBy(t => t.Key).Select(t => "'" + t.Value + "'"))}.",
                    "Use header names exactly as listed (or set headerMatch); nothing was written.");
            }
            throw AppendError("header_not_found", candidates.Count == 0
                ? $"No row in {(headerRow is null ? "rows 1..50" : "row " + headerRow)} contains any requested header."
                : $"Rows {string.Join(", ", candidates.Select(c => c.Row))} each contain only some requested headers; no single header row matches every record key.");
        }
        if (full.Length > 1)
            throw AppendError("ambiguous_header", $"Rows {string.Join(", ", full.Select(c => c.Row))} all contain every requested header; supply headerRow. No row was chosen.");
        var found = full[0];
        var duplicates = keys.Where(k => found.Map[k].Count > 1).ToArray();
        if (duplicates.Length > 0)
            throw AppendError("ambiguous_header", $"Header row {found.Row} has several columns for {string.Join(", ", duplicates.Select(d => "'" + d + "' (" + string.Join("/", found.Map[d].Select(x => ReadingPackage.Column(x.Column) + ":'" + x.Stored + "'")) + ")"))}; no column was chosen.");
        var columns = keys.ToDictionary(k => k, k => new AppendColumn(found.Map[k][0].Column, found.Map[k][0].Stored), comparer);

        // The header block is the run of populated header cells containing the keyed columns.
        var populated = found.Texts.Keys.Order().ToArray();
        int first = columns.Values.Min(c => c.Column), last = columns.Values.Max(c => c.Column);
        while (populated.Contains(first - 1)) first--;
        while (populated.Contains(last + 1)) last++;

        string? tableName = null;
        int lastRow = found.Row;
        foreach (var relation in SheetRelationships(parts, info.Part, "table"))
        {
            var table = Get(parts, ReadingPackage.Resolve(info.Part, relation)).Root!;
            if (Area((string?)table.Attribute("ref")) is not { } range || found.Row < range.R1 || found.Row > range.R2 || last < range.C1 || first > range.C2)
                continue;
            if (range.R1 != found.Row || (int?)table.Attribute("headerRowCount") is 0 || first < range.C1 || last > range.C2)
                throw AppendError("unsupported_edit", $"The header block {ReadingPackage.Column(first)}{found.Row}:{ReadingPackage.Column(last)}{found.Row} only partly matches table '{(string?)table.Attribute("name")}'; append to the table's own header row and columns.");
            if ((int?)table.Attribute("totalsRowCount") is > 0)
                throw AppendError("unsupported_edit", $"Table '{(string?)table.Attribute("name")}' has a totals row; appending would have to move it. Insert rows above the totals row with restructure_workbook, then write them with edit_workbook.");
            (first, last, lastRow, tableName) = (range.C1, range.C2, range.R2, (string?)table.Attribute("name"));
        }
        var block = Enumerable.Range(first, last - first + 1).ToHashSet();
        var previous = new Dictionary<int, StoredCell>();
        int limit = (tableName is null ? 1_048_576 : lastRow) + count;
        FoliraException Occupied(int row) => AppendError("rows_not_empty", $"Row {row} below the {(tableName is null ? "header block" : "table")} already holds values in {ReadingPackage.Column(first)}..{ReadingPackage.Column(last)}; appending would overwrite them.");
        bool tableData = false;
        var below = new List<int>();
        foreach (var row in reader.Rows(sheet, ct, found.Row + 1, Math.Min(1_048_576, limit), block))
        {
            if (tableName is null && row.Row > lastRow + count)
                break;
            bool used = row.Cells.Any(c => c.ValueType != "blank" || c.FormulaType is not null);
            if (!used)
                continue;
            if (tableName is not null)
            {
                if (row.Row <= lastRow) tableData = true; else below.Add(row.Row);
            }
            else if (row.Row == lastRow + 1)
                lastRow = row.Row;
            else if (row.Row > lastRow && row.Row <= lastRow + count)
                throw Occupied(row.Row);
        }
        // Excel keeps one empty data row in a header-only table: records then start there.
        if (tableName is not null && !tableData)
            lastRow = found.Row;
        if (below.FirstOrDefault(r => r > lastRow && r <= lastRow + count) is int blocked and > 0)
            throw Occupied(blocked);
        Require(lastRow + count <= 1_048_576, "Appended rows would pass the last worksheet row");
        if (lastRow > found.Row)
            foreach (var row in reader.Rows(sheet, ct, lastRow, lastRow, block))
                foreach (var cell in row.Cells)
                    previous[ReadingPackage.Address(cell.Address).Col] = cell;
        return new(info.Part, found.Row, first, last, lastRow, columns, found.Texts, previous, tableName);
    }

    // Conditional formatting and data validation ranges that end at the table's last row
    // within its columns grow with it, as Excel's own table expansion does. A one-row range
    // on the last row of a longer table is left alone; other ranges are not interpreted.
    static int ExtendTableRules(XElement worksheet, (int C1, int R1, int C2, int R2) table, int last)
    {
        int extended = 0;
        string Extend(string sqref) => string.Join(' ', sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(item =>
        {
            if (Area(item) is not { } a || a.R2 != table.R2 || a.R1 < table.R1 || a.C1 < table.C1 || a.C2 > table.C2 || a.R1 == a.R2 && a.R1 != table.R1 + 1)
                return item;
            extended++;
            return $"{ReadingPackage.Column(a.C1)}{a.R1}:{ReadingPackage.Column(a.C2)}{last}";
        }));
        foreach (var rule in worksheet.Descendants().Where(e => e.Name == S + "conditionalFormatting" || e.Name == S + "dataValidation"))
            if ((string?)rule.Attribute("sqref") is string sqref)
                rule.SetAttributeValue("sqref", Extend(sqref));
        // x14 extension rules carry their range in an xm:sqref child element.
        foreach (var sqref in worksheet.Descendants().Where(e => e.Name.LocalName == "sqref" && e.Parent?.Name.LocalName is "conditionalFormatting" or "dataValidation" && !e.HasElements))
            sqref.Value = Extend(sqref.Value);
        return extended;
    }

    public static (IReadOnlyList<string> Notes, object Appended) AppendRows(string source, string output, string sheet, Dictionary<string, JsonElement>[] records, int? headerRow, string headerMatch, bool fillFormulas, CancellationToken ct)
    {
        Require(records is { Length: > 0 and <= MaxAppendRows }, "Supply 1.." + MaxAppendRows + " records");
        Require(!string.IsNullOrWhiteSpace(sheet) && sheet.Length <= 128, "Invalid sheet name");
        Require(headerRow is null or (>= 1 and <= 1_048_575), "headerRow 1..1048575");
        TextMatch.Validate(headerMatch, TextMatch.HeaderModes, "headerMatch");
        var comparer = TextMatch.Comparer(headerMatch);
        var keys = new List<string>();
        foreach (var record in records)
        {
            Require(record is { Count: > 0 and <= 256 }, "Each record needs 1..256 header keys");
            foreach (string key in record.Keys)
            {
                Require(!string.IsNullOrWhiteSpace(key) && key.Length <= 128, "Header keys must be 1..128 characters");
                string normalized = TextMatch.Normalize(key, headerMatch);
                if (!keys.Contains(normalized, comparer))
                    keys.Add(normalized);
            }
            Require(record.Keys.Select(k => TextMatch.Normalize(k, headerMatch)).Distinct(comparer).Count() == record.Count, "A record names the same header twice under headerMatch");
        }
        var parts = WorkbookPackage(source);
        var original = new Dictionary<string, byte[]>(parts, StringComparer.Ordinal);
        var workbook = Get(parts, "xl/workbook.xml");
        ValidateWorkbookForEdit(workbook);
        foreach (var name in WorksheetParts(parts))
            ValidateWorksheetForEdit(Get(parts, name));
        var target = LocateAppend(parts, source, sheet, [.. keys], headerRow, headerMatch, records.Length, ct);
        Require((long)records.Length * (target.LastColumn - target.FirstColumn + 1) <= MaxAppendCells, "Appended cells max" + MaxAppendCells + " per call");
        Require(records.Sum(r => r.Values.Sum(v => v.ValueKind == JsonValueKind.String ? (long)v.GetString()!.Length : v.ValueKind == JsonValueKind.Object ? 8192 : 0)) <= 1_000_000, "Record text max1million characters");

        var sheetXml = Get(parts, target.Part);
        var data = sheetXml.Root!.Element(S + "sheetData") ?? throw new InvalidDataException("Worksheet without sheetData");
        var previousRow = data.Elements(S + "row").SingleOrDefault(r => (int?)r.Attribute("r") == target.LastRow && target.LastRow > target.HeaderRow);
        var targetRows = data.Elements(S + "row").Where(r => (int?)r.Attribute("r") > target.LastRow && (int?)r.Attribute("r") <= target.LastRow + records.Length).ToDictionary(r => (int)r.Attribute("r")!);
        // The cell above sets the style; without one, a styled blank placeholder, then the
        // row's (a new row copies the previous row's) or the column's style.
        string? Style(int column, int rowNumber)
        {
            if (previousRow?.Elements(S + "c").SingleOrDefault(c => (string?)c.Attribute("r") == ReadingPackage.Column(column) + target.LastRow) is { } above)
                return (string?)above.Attribute("s");
            var row = targetRows.GetValueOrDefault(rowNumber);
            if (row?.Elements(S + "c").SingleOrDefault(c => (string?)c.Attribute("r") == ReadingPackage.Column(column) + rowNumber) is { } placeholder)
                return (string?)placeholder.Attribute("s");
            return InheritedStyle(sheetXml.Root, row ?? previousRow, column);
        }
        var filled = new Dictionary<int, string>();
        bool formulas = false;
        var rowsWritten = new List<(int Row, List<XElement> Cells)>();
        for (int i = 0; i < records.Length; i++)
        {
            int rowNumber = target.LastRow + 1 + i;
            var values = records[i].ToDictionary(p => TextMatch.Normalize(p.Key, headerMatch), p => p.Value, comparer);
            var cells = new List<XElement>();
            for (int column = target.FirstColumn; column <= target.LastColumn; column++)
            {
                string address = ReadingPackage.Column(column) + rowNumber;
                var key = target.Keys.FirstOrDefault(k => k.Value.Column == column).Key;
                var cell = E(S, "c", new XAttribute("r", address));
                if (Style(column, rowNumber) is string style)
                    cell.SetAttributeValue("s", style);
                if (key is not null && values.TryGetValue(key, out var value))
                {
                    var (kind, text, number, boolean, formula) = AppendValue(target.Keys[key].Header, value);
                    if (kind == "text") { cell.SetAttributeValue("t", "inlineStr"); cell.Add(E(S, "is", E(S, "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text))); }
                    if (kind == "number") cell.Add(E(S, "v", N(number!.Value)));
                    if (kind == "boolean") { cell.SetAttributeValue("t", "b"); cell.Add(E(S, "v", boolean!.Value ? "1" : "0")); }
                    if (kind == "formula") { cell.Add(E(S, "f", formula)); formulas = true; }
                }
                else if (fillFormulas && target.Previous.TryGetValue(column, out var above) && above.FormulaType is not null)
                {
                    string? formula = above.FormulaType == "shared" ? above.DerivedFormula ?? (above.FormulaReference is not null ? above.Formula : null) : above.FormulaType == "normal" ? above.Formula : null;
                    var translated = formula is null ? new SharedFormulaTranslator.Result(null, "the formula above is not a plain or derivable shared formula") : SharedFormulaTranslator.Translate(formula, rowNumber - target.LastRow, 0);
                    if (translated.Formula is null)
                        throw AppendError("formula_fill_declined", $"Column {ReadingPackage.Column(column)} ('{target.Headers.GetValueOrDefault(column)}') holds a formula in row {target.LastRow} that cannot be filled down with certainty ({translated.Declined}).",
                            "Supply that column's value or {\"formula\": ...} in every record, or set fillFormulas=false; nothing was written.");
                    cell.Add(E(S, "f", translated.Formula));
                    filled.TryAdd(column, translated.Formula);
                    formulas = true;
                }
                if (cell.HasElements || cell.Attribute("s") is not null)
                    cells.Add(cell);
            }
            rowsWritten.Add((rowNumber, cells));
        }
        RefuseUnsafeTargets(parts, target.Part, sheetXml, rowsWritten.SelectMany(r => r.Cells).Select(c => new CellInput((string)c.Attribute("r")!, clear: true)).ToArray());
        SharedFormulaEditing.RefuseTouched(sheetXml, rowsWritten.SelectMany(r => r.Cells).Select(c => (string)c.Attribute("r")!));

        foreach (var (rowNumber, cells) in rowsWritten)
        {
            var row = data.Elements(S + "row").SingleOrDefault(r => (int?)r.Attribute("r") == rowNumber);
            if (row is null)
            {
                row = E(S, "row", new XAttribute("r", rowNumber));
                if (previousRow?.Attribute("s") is XAttribute rowStyle && (string?)previousRow.Attribute("customFormat") is "1" or "true")
                {
                    row.SetAttributeValue("s", rowStyle.Value);
                    row.SetAttributeValue("customFormat", 1);
                }
                var next = data.Elements(S + "row").FirstOrDefault(r => (int?)r.Attribute("r") > rowNumber);
                if (next is null) data.Add(row); else next.AddBeforeSelf(row);
            }
            foreach (var cell in cells)
            {
                int column = ReadingPackage.Address((string)cell.Attribute("r")!).Col;
                var existing = row.Elements(S + "c").SingleOrDefault(c => (string?)c.Attribute("r") == (string)cell.Attribute("r")!);
                if (existing is not null)
                {
                    // Only blank styled placeholders can be here; occupied rows were refused.
                    existing.ReplaceWith(cell);
                    continue;
                }
                WidenSpans(row, column);
                var after = row.Elements(S + "c").FirstOrDefault(c => ReadingPackage.Address((string)c.Attribute("r")!).Col > column);
                if (after is null) row.Add(cell); else after.AddBeforeSelf(cell);
            }
        }
        int tableEnd = 0, extendedRules = 0;
        if (target.Table is not null)
        {
            foreach (var relation in SheetRelationships(parts, target.Part, "table"))
            {
                string tablePart = ReadingPackage.Resolve(target.Part, relation);
                var table = Get(parts, tablePart);
                if ((string?)table.Root!.Attribute("name") != target.Table)
                    continue;
                var range = Area((string?)table.Root.Attribute("ref"))!.Value;
                tableEnd = Math.Max(range.R2, target.LastRow + records.Length);
                string reference = $"{ReadingPackage.Column(range.C1)}{range.R1}:{ReadingPackage.Column(range.C2)}{tableEnd}";
                table.Root.SetAttributeValue("ref", reference);
                table.Root.Element(S + "autoFilter")?.SetAttributeValue("ref", reference);
                PutCompact(parts, tablePart, table);
                if (tableEnd > range.R2)
                    extendedRules = ExtendTableRules(sheetXml.Root, range, tableEnd);
            }
        }
        UpdateDimension(sheetXml, rowsWritten.SelectMany(r => r.Cells).Select(c => (string)c.Attribute("r")!));
        PutCompact(parts, target.Part, sheetXml);
        var rels = Get(parts, "xl/_rels/workbook.xml.rels");
        bool chainRemoved = formulas && parts.ContainsKey("xl/calcChain.xml");
        if (formulas)
        {
            RemoveCalculationChain(parts, rels);
            Put(parts, "xl/_rels/workbook.xml.rels", rels);
        }
        RestoreUnchangedParts(original, parts);
        Save(output, parts);
        var validations = sheetXml.Descendants().Any(e => e.Name.LocalName == "dataValidations");
        var notes = CarriedContentNotes(parts, chainRemoved, records.Any(r => r.Values.Any(v => v.ValueKind == JsonValueKind.String)) && parts.Keys.Any(n => n.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase)), validations);
        const string Fixed = "chart series, defined names, PivotTable sources, formulas with fixed ranges and other conditional formatting or data validation ranges keep their previous last row; extend them in Excel if they should cover the new rows.";
        notes.Add(target.Table is null
            ? "No range was extended: " + Fixed
            : $"The table ref and autofilter now end at row {tableEnd}" + (extendedRules > 0 ? $"; {extendedRules} conditional formatting or data validation range(s) that ended at the table's last row within its columns were extended with it" : "") + ". Otherwise " + Fixed);
        return (notes, new
        {
            sheet,
            headerRow = target.HeaderRow,
            table = target.Table,
            block = ReadingPackage.Column(target.FirstColumn) + target.HeaderRow + ":" + ReadingPackage.Column(target.LastColumn) + target.HeaderRow,
            firstRow = target.LastRow + 1,
            lastRow = target.LastRow + records.Length,
            rows = records.Length,
            columns = target.Keys.Select(k => new { header = k.Key, storedHeader = k.Value.Header, column = ReadingPackage.Column(k.Value.Column) }).ToArray(),
            filledFormulas = filled.OrderBy(f => f.Key).Select(f => new { column = ReadingPackage.Column(f.Key), header = target.Headers.GetValueOrDefault(f.Key), firstRowFormula = f.Value }).ToArray(),
            styles = target.LastRow > target.HeaderRow ? "copied from row " + target.LastRow.ToString(CultureInfo.InvariantCulture) + "; cells with nothing above take their row or column style" : "the block had no data row to copy from; cells take their row or column style",
            matching = "headers: " + TextMatch.Describe(headerMatch) + (headerRow is null ? "; detected headers scan rows 1..50" : "")
        });
    }
}

public partial class Tools
{
    [McpServerTool(Name = "append_rows", Title = "Append workbook rows",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Append XLSX records {header: value} below a header block or Excel table (ref/autofilter extended); value is string/number/boolean/null or {formula}. Headers found as in find_rows; unknown or ambiguous headers are errors. Copies the previous row's styles; fills formulas down (fillFormulas). expectedRevision+outputPath; max 1000 rows/10000 cells.")]
    public Task<CallToolResult> AppendRows(string path, string outputPath, string expectedRevision, string sheet, Dictionary<string, JsonElement>[] records, int? headerRow = null, [HeaderModes] string headerMatch = "exact", bool fillFormulas = true, bool overwrite = false, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => WriteGuard(async () =>
        {
            IReadOnlyList<string> notes = [];
            object appended = new { };
            var published = await Writes.Write(outputPath, ".xlsx", path, expectedRevision, overwrite, cancellationToken, async (source, output) =>
            {
                (notes, appended) = PackageWriter.AppendRows(source!, output, sheet, records, headerRow, headerMatch, fillFormulas, cancellationToken);
                await Writes.Recalculate(output, sheet, cancellationToken);
            });
            var result = JsonSerializer.SerializeToNode(WithNotes(published, notes))!.AsObject();
            result["appended"] = JsonSerializer.SerializeToNode(appended);
            return result;
        }, progress);
}
