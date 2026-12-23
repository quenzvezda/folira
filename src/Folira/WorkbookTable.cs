using System.Globalization;
using static Folira.ReadingPackage;

namespace Folira;

// read format "table": one item per selected row with typed values in column order.
// Number formats and interpretation statuses are listed once in metadata.table.formats, and
// metadata.table.columnFormats says which one each column has; a row's formats lists only the
// cells that differ from their column. Formulas and other exceptions go into a sparse notes
// object. Dates are ISO text without their serial number, which format compact shows.
public sealed partial class WorkbookReader
{
    const string DefaultStatus = "numeric; display formatting not applied";

    sealed record TableFormat(string? NumberFormat, bool NumberFormatAbsent, string? InterpretationStatus);

    // Number and ISO-date cells whose format or status differs from plain General carry a format.
    static TableFormat? FormatOf(StoredCell cell)
    {
        if (cell.ValueType is not ("number" or "iso-date")) return null;
        bool plain = cell.NumberFormat == "General" && cell.InterpretationStatus is null or DefaultStatus;
        return plain ? null : new TableFormat(cell.NumberFormat, cell.NumberFormat is null, cell.InterpretationStatus);
    }

    // The legend in first-seen order over every selected cell, independent of skipBlanks and
    // paging, so an index means the same thing on every page of one query.
    List<TableFormat> TableLegend(RangeSelection[] selections, Dictionary<(string Sheet, string Address), StoredCell> selected)
    {
        var legend = new List<TableFormat>();
        for (int i = 0; i < selections.Length; i++)
        {
            var rect = Rectangle(selections[i].Range);
            for (int row = rect.R1; row <= rect.R2; row++)
                for (int col = rect.C1; col <= rect.C2; col++)
                    if (selected.TryGetValue((selections[i].Sheet!, Column(col) + row), out var cell) && FormatOf(cell) is { } format && !legend.Contains(format))
                        legend.Add(format);
        }
        return legend;
    }

    // The format index most numbers of a column have (null: General), by column letter, for the
    // columns of one selection that have formatted numbers.
    Dictionary<string, int> ColumnFormats(RangeSelection selection, Dictionary<(string Sheet, string Address), StoredCell> selected, List<TableFormat> legend)
    {
        var rect = Rectangle(selection.Range);
        var result = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int col = rect.C1; col <= rect.C2; col++)
        {
            var counts = new Dictionary<int, int>();
            for (int row = rect.R1; row <= rect.R2; row++)
                if (selected.TryGetValue((selection.Sheet!, Column(col) + row), out var cell) && cell.ValueType is "number" or "iso-date")
                {
                    int index = FormatOf(cell!) is { } format ? legend.IndexOf(format) : -1;
                    counts[index] = counts.GetValueOrDefault(index) + 1;
                }
            if (counts.Count == 0) continue;
            int common = counts.OrderByDescending(c => c.Value).ThenBy(c => c.Key).First().Key;
            if (common >= 0) result[Column(col)] = common;
        }
        return result;
    }

    // columns[selection][k] is the column letter of values[k]; formats is the legend that
    // columnFormats and a row's formats index, present only when some selected cell needs it.
    object TableMetadata(RangeSelection[] selections, CancellationToken ct)
    {
        var selected = SelectedCells(selections, ct);
        var legend = TableLegend(selections, selected);
        var table = new Dictionary<string, object?>
        {
            ["columns"] = selections.Select(s =>
            {
                var rect = Rectangle(s.Range);
                return Enumerable.Range(rect.C1, rect.C2 - rect.C1 + 1).Select(Column).ToArray();
            }).ToArray()
        };
        if (legend.Count > 0)
            table["columnFormats"] = selections.Select(s => ColumnFormats(s, selected, legend)).ToArray();
        if (legend.Count > 0)
            table["formats"] = legend.Select(f =>
            {
                var entry = new Dictionary<string, object?>(StringComparer.Ordinal);
                if (f.NumberFormatAbsent) entry["numberFormatAbsent"] = true; else entry["numberFormat"] = f.NumberFormat;
                if (f.InterpretationStatus is not null) entry["interpretationStatus"] = f.InterpretationStatus;
                return entry;
            }).ToArray();
        return table;
    }

    IEnumerable<object> TableRows(RangeSelection[] selections, CancellationToken ct, bool skipBlanks, int? maxTextChars)
    {
        var selected = SelectedCells(selections, ct);
        var legend = TableLegend(selections, selected);
        for (int i = 0; i < selections.Length; i++)
        {
            var s = selections[i];
            var rect = Rectangle(s.Range);
            var columnFormats = ColumnFormats(s, selected, legend);
            for (int row = rect.R1; row <= rect.R2; row++)
            {
                ct.ThrowIfCancellationRequested();
                var values = new object?[rect.C2 - rect.C1 + 1];
                Dictionary<string, int?>? formats = null;
                List<string>? clipped = null;
                int filled = 0;
                Dictionary<string, object?>? notes = null;
                bool any = false;
                var fills = new List<(int, string?)>();
                for (int col = rect.C1; col <= rect.C2; col++)
                {
                    string letter = Column(col);
                    if (!selected.TryGetValue((s.Sheet!, letter + row), out var cell)) continue;
                    int k = col - rect.C1;
                    if (cell.FillColor is not null) fills.Add((col, cell.FillColor));
                    if (cell.ValueType != "blank" || cell.FormulaType is not null) any = true;
                    var (value, exact) = TableValue(cell);
                    bool cut = false;
                    values[k] = cell.ValueType == "string" ? Clip(value, maxTextChars, out cut) : value;
                    if (cut) (clipped ??= []).Add(letter);
                    if (value is not null) filled = k + 1;
                    if (cell.ValueType is "number" or "iso-date")
                    {
                        int? index = FormatOf(cell) is { } format ? legend.IndexOf(format) : null;
                        if (index != (columnFormats.TryGetValue(letter, out int common) ? common : null)) (formats ??= new(StringComparer.Ordinal))[letter] = index;
                    }
                    if (TableNote(cell, exact) is { } note)
                        (notes ??= new(StringComparer.Ordinal))[letter] = note;
                }
                if (skipBlanks && !any) continue;
                var item = new Dictionary<string, object?> { ["selection"] = i, ["row"] = row, ["values"] = filled == values.Length ? values : values[..filled] };
                if (clipped is not null) item["clipped"] = clipped;
                if (IsHidden(s.Sheet!, row)) item["hidden"] = true;
                if (FillRuns(fills) is { } colors) item["fills"] = colors;
                if (formats is not null) item["formats"] = formats;
                if (notes is not null) item["notes"] = notes;
                yield return item;
            }
        }
    }

    // One find_rows match. compact/detailed list each requested header with its cell; table keys
    // typed values (as in read table) by the requested header and keeps a sparse note
    // for formulas, values that are not the exact stored value, and numbers whose format was
    // interpreted or could not be, so a date serial is never mistaken for a plain number.
    // fillColor: the fill the row was found by, whose cells may be outside the requested columns.
    object LookupRow(string sheet, int row, List<StoredCell> cells, IEnumerable<(string Header, int Column)> columns, string format, string? fillColor = null, int? maxTextChars = null)
    {
        StoredCell CellAt(int column) => cells.SingleOrDefault(c => Address(c.Address).Col == column) ?? Blank(Column(column) + row);
        void AddAppearance(Dictionary<string, object?> found)
        {
            if (IsHidden(sheet, row)) found["hidden"] = true;
            if (fillColor is not null)
                found["fillCells"] = FillAreas(cells, fillColor, row);
        }
        if (format != "table")
        {
            var full = new Dictionary<string, object?> { ["sheet"] = sheet, ["row"] = row, ["locator"] = Sheet(sheet).Part + "#row:" + row };
            AddAppearance(full);
            full["values"] = columns.Select(c => { var cell = CellAt(c.Column); return new { header = c.Header, cell = format == "compact" ? (object)CompactCell(cell) : cell }; }).ToArray();
            return full;
        }
        Dictionary<string, string>? fills = null;
        List<string>? clipped = null;
        var values = new Dictionary<string, object?>(StringComparer.Ordinal);
        Dictionary<string, object?>? notes = null;
        foreach (var (header, column) in columns)
        {
            var cell = CellAt(column);
            var (value, exact) = TableValue(cell);
            bool cut = false;
            values[header] = cell.ValueType == "string" ? Clip(value, maxTextChars, out cut) : value;
            if (cut) (clipped ??= []).Add(header);
            if (cell.FillColor is not (null or White)) (fills ??= new(StringComparer.Ordinal))[header] = cell.FillColor;
            var note = TableNote(cell, exact);
            // An interpreted date or time explains itself; other formats decide what the number means.
            if (cell.ValueType == "number" && cell.Interpretation is null && cell.InterpretationStatus is not (null or DefaultStatus) || cell.InterpretationStatus?.StartsWith("duration", StringComparison.Ordinal) == true)
            {
                note ??= new(StringComparer.Ordinal);
                if (cell.NumberFormat is null) note["NumberFormatAbsent"] = true; else note["NumberFormat"] = cell.NumberFormat;
                note["InterpretationStatus"] = cell.InterpretationStatus;
            }
            if (note is not null)
                (notes ??= new(StringComparer.Ordinal))[header] = note;
        }
        var item = new Dictionary<string, object?> { ["sheet"] = sheet, ["row"] = row, ["values"] = values };
        if (clipped is not null) item["clipped"] = clipped;
        AddAppearance(item);
        if (fills is not null) item["fills"] = fills;
        if (notes is not null) item["notes"] = notes;
        return item;
    }

    // The cells of a row with one fill, neighbours as a range: ["A7","L7:M7"].
    string[] FillAreas(List<StoredCell> cells, string color, int row)
    {
        var areas = new List<(int First, int Last)>();
        foreach (int column in cells.Where(c => c.FillColor == color).Select(c => Address(c.Address).Col))
            if (areas.Count > 0 && areas[^1].Last + 1 == column) areas[^1] = (areas[^1].First, column);
            else areas.Add((column, column));
        return areas.Select(a => Column(a.First) + row + (a.First == a.Last ? "" : ":" + Column(a.Last) + row)).ToArray();
    }

    // maxTextChars: longer texts are cut and the row names their columns in clipped.
    static object? Clip(object? value, int? maxTextChars, out bool cut)
    {
        cut = value is string text && text.Length > maxTextChars;
        if (!cut) return value;
        string whole = (string)value!;
        int keep = char.IsHighSurrogate(whole[maxTextChars!.Value - 1]) ? maxTextChars.Value - 1 : maxTextChars.Value;
        return whole[..keep] + "...";
    }

    internal static void ValidateTextLimit(int? maxTextChars, string format)
    {
        if (maxTextChars is null) return;
        if (maxTextChars is < 10 or > 64000) throw new InputException("maxTextChars must be 10..64000.");
        if (format != "table") throw new InputException("maxTextChars applies to format table only.");
    }

    // exact: the value shown is the stored value itself (not an interpretation or a fallback).
    static (object? Value, bool Exact) TableValue(StoredCell cell)
    {
        switch (cell.ValueType)
        {
            case "blank": return (null, true);
            case "string": case "iso-date": return (cell.Value, true);
            case "boolean": return (cell.Value == "true", true);
            case "image":
                var picture = new Dictionary<string, object?> { ["image"] = cell.Image!.Part, ["bytes"] = cell.Image.Bytes };
                if (cell.Image.AltText is not null) picture["altText"] = cell.Image.AltText;
                return (picture, true);
            case "error": return (new Dictionary<string, string?> { ["error"] = cell.Value }, true);
            case "number":
                if (cell.Interpretation is not null) return (cell.Interpretation, false);
                // A JSON number only when it reads back as the stored text; "1.0" or 18+ digit
                // values keep their exact stored text in the note.
                if (double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) && double.IsFinite(n))
                    return (n, n.ToString("R", CultureInfo.InvariantCulture) == cell.Value);
                return (cell.Value, false);
            default: return (cell.Value, false);
        }
    }

    static Dictionary<string, object?>? TableNote(StoredCell cell, bool exact)
    {
        var note = new Dictionary<string, object?>(StringComparer.Ordinal);
        void Add(string name, object? value) { if (value is not null) note[name] = value; }
        if (!exact && cell.Interpretation is null) { Add("ValueType", cell.ValueType); Add("Value", cell.Value); }
        Add("Formula", cell.Formula); Add("FormulaType", cell.FormulaType); Add("FormulaReference", cell.FormulaReference); Add("SharedFormulaIndex", cell.SharedFormulaIndex);
        if (cell.FormulaType is not null && cell.RawValue is null) note["RawValueAbsent"] = true;
        Add("DerivedFormula", cell.DerivedFormula); Add("DerivedFormulaStatus", cell.DerivedFormulaStatus);
        return note.Count == 0 ? null : note;
    }
}
