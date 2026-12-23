using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WorkbookReader : IDisposable
{
    // The OpenXML package of an .xlsx file; a .csv/.tsv file has none and is read through
    // delimited instead, as one worksheet with text values. Members that need package parts
    // (structures, comments) refuse a delimited file.
    readonly ZipArchive? package;
    readonly DelimitedText? delimited;
    // The tables of an HTML file (HtmlSheets): an internal package that replace_values never writes.
    readonly bool htmlTables;
    ZipArchive zip => package ?? throw new InputException("A CSV file has no workbook package parts such as comments, defined names or tables.");
    readonly List<string> strings = [];
    readonly List<string?> formats = [];
    public bool Date1904
    {
        get;
    }
    public List<SheetInfo> Sheets { get; } = [];
    public List<object> UnsupportedSheets { get; } = [];
    public WorkbookReader(string path, CsvOptions? csv = null, CancellationToken ct = default)
    {
        if (DelimitedText.Is(path))
        {
            delimited = new DelimitedText(path, csv, ct);
            Sheets.Add(new(DelimitedText.SheetName, DelimitedText.SheetName, "visible"));
            return;
        }
        if (csv is not null)
            throw new InputException("csv applies to .csv and .tsv files only.");
        // .xlsm has the same workbook parts; its VBA part is never read. An .xls/.xlsb path reaches
        // the reader only when its content is an .xlsx package (LegacyConversions.Attach).
        if (Path.GetExtension(path).ToLowerInvariant() is not (".xlsm" or ".xls" or ".xlsb")) Kind(path, ".xlsx");
        htmlTables = HtmlSheets.Is(path);
        package = Open(path);
        var zip = package;
        try
        {
            var wb = Load(zip, "xl/workbook.xml");
            if (wb.Root?.Name != S + "workbook") throw Unsupported("Workbook namespace/root is outside the supported transitional OpenXML subset.");
            Date1904 = (string?)wb.Root?.Element(S + "workbookPr")?.Attribute("date1904") is "1" or "true";
            var rels = Relationships(zip, "xl/workbook.xml");
            foreach (var sheet in wb.Descendants(S + "sheet"))
            {
                if (string.IsNullOrWhiteSpace((string?)sheet.Attribute("name")) || ((string?)sheet.Attribute("name"))!.Length > 128)
                    throw new InvalidDataException("Sheet name bound");
                var rel = rels.SingleOrDefault(x => (string?)x.Attribute("Id") == (string?)sheet.Attribute(R + "id")) ?? throw new InvalidDataException("Sheet relationship missing");
                if (!((string?)rel.Attribute("Type") ?? "").EndsWith("/worksheet", StringComparison.Ordinal))
                {
                    UnsupportedSheets.Add(new
                    {
                        sheet = (string?)sheet.Attribute("name"),
                        type = (string?)rel.Attribute("Type"),
                        supported = false
                    });
                    continue;
                }
                Sheets.Add(new((string)sheet.Attribute("name")!, Resolve("xl/workbook.xml", rel), (string?)sheet.Attribute("state") ?? "visible"));
            }
            if (Sheets.Count > (htmlTables ? HtmlSheets.MaxSheets : 100) || Sheets.Select(s => s.Name).Distinct().Count() != Sheets.Count)
                throw new InvalidDataException("Worksheet bounds");
            if (zip.GetEntry("xl/sharedStrings.xml") is not null)
                foreach (var si in Load(zip, "xl/sharedStrings.xml").Root!.Elements(S + "si"))
                {
                    string value = Text(si.Descendants(S + "t").Where(t => !t.Ancestors(S + "rPh").Any()));
                    TextBound(value);
                    strings.Add(value);
                }
            if (zip.GetEntry("xl/styles.xml") is not null)
            {
                var styles = Load(zip, "xl/styles.xml");
                var custom = styles.Descendants(S + "numFmt").ToDictionary(x => (int)x.Attribute("numFmtId")!, x => (string?)x.Attribute("formatCode"));
                foreach (var xf in styles.Root!.Element(S + "cellXfs")?.Elements(S + "xf") ?? [])
                {
                    int id = (int?)xf.Attribute("numFmtId") ?? 0;
                    formats.Add(custom.GetValueOrDefault(id) ?? BuiltIn(id));
                }
                LoadFills(styles.Root!, rels);
            }
        }
        catch { zip.Dispose(); throw; }
    }
    static string? BuiltIn(int id) => id switch { 0 => "General", 1 => "0", 2 => "0.00", 9 => "0%", 10 => "0.00%", 14 => "mm-dd-yy", 15 => "d-mmm-yy", 16 => "d-mmm", 17 => "mmm-yy", 18 => "h:mm AM/PM", 19 => "h:mm:ss AM/PM", 20 => "h:mm", 21 => "h:mm:ss", 22 => "m/d/yy h:mm", 45 => "mm:ss", 46 => "[h]:mm:ss", 47 => "mmss.0", _ => null };
    // Names the worksheets that do exist, so a guessed name such as Sheet1 can be corrected in one step.
    public FoliraException SheetNotFound(string name)
    {
        static string Clip(string text) => text.Length > 64 ? text[..64] + "..." : text;
        var names = Sheets.Take(20).Select(s => "\"" + Clip(s.Name) + "\"").ToList();
        if (Sheets.Count > 20) names.Add("and " + (Sheets.Count - 20) + " more");
        string available = names.Count == 0 ? "The workbook has no supported worksheets." : "Worksheets: " + string.Join(", ", names) + ".";
        return new FoliraException("sheet_not_found", $"Worksheet \"{Clip(name)}\" does not exist or is not a supported worksheet. {available}", "Use one of the listed worksheet names exactly; names are case-sensitive here.");
    }
    SheetInfo Sheet(string name) => Sheets.SingleOrDefault(s => s.Name == name) ?? throw SheetNotFound(name);
    // A request may omit the sheet name when the workbook has exactly one worksheet.
    public string SheetOrOnly(string? name)
    {
        if (name is not null) return name;
        if (Sheets.Count == 1) return Sheets[0].Name;
        throw new InputException($"sheet is required: this workbook has {Sheets.Count} worksheets.", "Name the worksheet; inspect lists them.");
    }
    public RangeSelection[] WithSheets(RangeSelection[] selections) =>
        selections.Select(s => s is null || s.Sheet is not null ? s! : s with { Sheet = SheetOrOnly(null) }).ToArray();
    // True for a .csv/.tsv file read as the single worksheet "csv".
    public bool IsDelimited => delimited is not null;
    public object? CsvDialect => delimited?.Dialect;
    // The last row of this file's sheets: the worksheet limit, or the CSV record limit.
    internal int MaxRow => delimited is null ? SheetRows : DelimitedText.MaxRecords;
    // Addresses and ranges of this file, so a CSV row may pass row 1048576.
    internal (int Col, int Row) Address(string address) => ReadingPackage.AddressIn(address, MaxRow);
    internal (int C1, int R1, int C2, int R2) Rectangle(string range) => ReadingPackage.RectangleIn(range, MaxRow);
    public IEnumerable<(int Row, List<StoredCell> Cells)> Rows(string name, CancellationToken ct = default, int minRow = 1, int maxRow = int.MaxValue, ISet<int>? selectedColumns = null)
        => delimited is null ? PackageRows(name, ct, minRow, maxRow, selectedColumns) : DelimitedRows(name, ct, minRow, maxRow, selectedColumns);
    IEnumerable<(int Row, List<StoredCell> Cells)> DelimitedRows(string name, CancellationToken ct, int minRow, int maxRow, ISet<int>? selectedColumns)
    {
        Sheet(name);
        foreach (var row in delimited!.Rows(minRow, maxRow, selectedColumns, ct))
            yield return row;
    }
    IEnumerable<(int Row, List<StoredCell> Cells)> PackageRows(string name, CancellationToken ct, int minRow, int maxRow, ISet<int>? selectedColumns)
    {
        var sheet = Sheet(name);
        int scanned = 0, prior = 0;
        bool skippedRow = false;
        var shared = new SharedFormulaTracker();
        using var r = Reader(zip.GetEntry(sheet.Part)!.Open());
        while (r.Read())
        {
            ct.ThrowIfCancellationRequested();
            if (skippedRow && r.NodeType == XmlNodeType.Element && r.LocalName == "c" && r.NamespaceURI == S.NamespaceName && ++scanned > MaxScanCells)
                throw new FoliraException("scan_limit", "Worksheet scan exceeds 2000000 stored cells.", "Use a smaller worksheet; no complete result is claimed.");
            if (skippedRow)
                ObserveSkippedNode(r, shared);
            if (r.NodeType != XmlNodeType.Element || r.LocalName != "row" || r.NamespaceURI != S.NamespaceName)
                continue;
            int row = int.Parse(r.GetAttribute("r") ?? throw new InvalidDataException("Missing row address"), CultureInfo.InvariantCulture);
            if (row <= prior || row > 1048576)
                throw new InvalidDataException("Unordered/invalid row");
            prior = row;
            if (row > maxRow)
                yield break;
            bool hidden = r.GetAttribute("hidden") is "1" or "true";
            if (hidden) NoteHidden(name, row);
            skippedRow = row < minRow;
            if (skippedRow)
                continue;
            var cells = new List<StoredCell>();
            int priorColumn = 0;
            using var sub = r.ReadSubtree();
            while (sub.Read())
            {
                if (sub.NodeType != XmlNodeType.Element || sub.LocalName != "c" || sub.NamespaceURI != S.NamespaceName)
                    continue;
                if (++scanned > MaxScanCells)
                    throw new FoliraException("scan_limit", "Worksheet scan exceeds 2000000 stored cells.", "Use a smaller worksheet; no complete search/inspection result is claimed.");
                using var cellReader = sub.ReadSubtree();
                cellReader.Read();
                var address = cellReader.GetAttribute("r") ?? throw new InvalidDataException("Missing cell address");
                var pos = Address(address);
                if (pos.Row != row || pos.Col <= priorColumn)
                    throw new InvalidDataException("Unordered/duplicate cell");
                priorColumn = pos.Col;
                if (selectedColumns is not null && !selectedColumns.Contains(pos.Col))
                {
                    ObserveUnselectedCell(cellReader, address, shared);
                    continue;
                }
                var cell = ParseCell(cellReader, address, shared);
                cells.Add(hidden ? cell with { RowHidden = true } : cell);
            }
            yield return (row, cells);
        }
    }
    static string BoundedElementText(XmlReader reader)
    {
        using var sub = reader.ReadSubtree();
        var text = new System.Text.StringBuilder();
        char[] buffer = new char[4096];
        while (sub.Read())
            if (sub.NodeType is XmlNodeType.Text or XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace)
            {
                int read;
                while ((read = sub.ReadValueChunk(buffer, 0, buffer.Length)) != 0)
                {
                    if (text.Length + read > 64000)
                        throw new FoliraException("item_limit", "A cell text/formula exceeds 64000 characters.", "Use a smaller supported document; raw values are never silently shortened.");
                    text.Append(buffer, 0, read);
                }
            }
        return text.ToString();
    }
    StoredCell ParseCell(XmlReader reader, string address, SharedFormulaTracker shared)
    {
        string? type = reader.GetAttribute("t"), raw = null, formula = null, ft = null, fr = null, si = null;
        string? styleText = reader.GetAttribute("s"), valueMetadata = reader.GetAttribute("vm");
        var inline = new System.Text.StringBuilder();
        bool hasFormula = false;
        while (reader.Read())
        {
            if (reader.NodeType != XmlNodeType.Element || reader.NamespaceURI != S.NamespaceName)
                continue;
            if (reader.LocalName == "v")
                raw = BoundedElementText(reader);
            else if (reader.LocalName == "f")
            {
                hasFormula = true;
                ft = reader.GetAttribute("t") ?? "normal";
                fr = reader.GetAttribute("ref");
                si = reader.GetAttribute("si");
                formula = BoundedElementText(reader);
            }
            else if (reader.LocalName == "rPh")
            {
                using var phonetic = reader.ReadSubtree();
                while (phonetic.Read())
                {
                }
            }
            else if (reader.LocalName == "t")
            {
                inline.Append(BoundedElementText(reader));
                TextBound(inline.ToString());
            }
        }
        string? value = raw;
        string valueType = type switch
        {
            "s" or "inlineStr" or "str" => "string",
            "b" => "boolean",
            "e" => "error",
            "d" => "iso-date",
            null or "n" => raw is null ? "blank" : "number",
            _ => "unsupported:" + type
        };
        if (type == "s")
        {
            if (!int.TryParse(raw, out int idx) || idx < 0 || idx >= strings.Count)
                throw new InvalidDataException("Shared string reference");
            value = strings[idx];
        }
        if (type == "inlineStr")
            value = inline.ToString();
        if (type == "b")
        {
            if (raw is not ("0" or "1"))
                throw new InvalidDataException("Boolean value");
            value = raw == "1" ? "true" : "false";
        }
        // A picture placed in the cell is stored as the error #VALUE!, which RawValue keeps.
        var image = ImageOf(valueMetadata);
        if (image is not null)
            (value, valueType) = (null, "image");
        int style = styleText is null ? 0 : int.Parse(styleText, CultureInfo.InvariantCulture);
        if (style < 0 || style >= formats.Count && style != 0)
            throw new InvalidDataException("Invalid style index");
        string? format = style < formats.Count ? formats[style] : "General", interpreted = null, status = null;
        if (valueType == "number")
            (interpreted, status) = Interpret(raw!, format, Date1904);
        string semantics = !hasFormula ? "stored value" : "stored formula + cached result; not recalculated";
        if (hasFormula && raw is null)
            semantics += "; cached result absent";
        string? derived = null, derivedStatus = null;
        if (ft == "shared" && fr is not null)
            shared.ObserveMaster(si, address, fr, formula ?? "");
        else if (ft == "shared")
            (derived, derivedStatus) = shared.Derive(si, address, !string.IsNullOrEmpty(formula));
        if (ft == "shared")
            semantics += derived is null ? "; shared formula text only at master; follower not expanded" : "; shared formula follower; DerivedFormula translated from the master, not stored text";
        return new(address, raw, value, valueType, formula, ft, fr, si, semantics, format, interpreted, status, derived, derivedStatus, image, fillColors.ElementAtOrDefault(style));
    }
    // A date without a time of day is just the date; fractions of a second only where there are any.
    static string Iso(DateTime time) => time.ToString(time.TimeOfDay == TimeSpan.Zero ? "yyyy-MM-dd" : "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture);
    internal static (string?, string?) Interpret(string raw, string? format, bool date1904)
    {
        if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) || !double.IsFinite(n))
            return (null, "unsupported_numeric_value");
        if (format is null)
            return (null, "unsupported_number_format");
        // Locale, conditional and complex custom formats deliberately remain uninterpreted.
        string f = Regex.Replace(format, "\"[^\"]*\"|\\\\.", "").ToLowerInvariant();
        if (f == "general" || f is "0" or "0.00" or "0%" or "0.00%")
            return (null, "numeric; display formatting not applied");
        if (f.Contains(';') || f.Contains("[$") || f.Contains('_') || f.Contains('*'))
            return (null, "unsupported_number_format");
        string withoutDuration = Regex.Replace(f, @"\[(h+|m+|s+)\]", "");
        if (withoutDuration.Contains('[') || withoutDuration.Contains(']'))
            return (null, "unsupported_number_format");
        if (Regex.IsMatch(f, @"\[(h+|m+|s+)\]"))
            return (Math.Abs(n) < 1000000 ? (n * 86400).ToString("R", CultureInfo.InvariantCulture) : null, "duration_seconds; stored day fraction, not a calendar date");
        if (f.Contains('[') || f.Contains(']'))
            return (null, "unsupported_number_format");
        bool date = f.Contains('y') || f.Contains('d'), time = f.Contains('h') || f.Contains('s');
        if (!date && time)
            return (n is >= 0 and < 1 ? TimeSpan.FromDays(n).ToString("c", CultureInfo.InvariantCulture) : null, n is >= 0 and < 1 ? "time_of_day; no calendar date" : "time_format_outside_one_day; raw retained");
        if (!date)
            return (null, "unsupported_number_format");
        if (n < 0 || n > 2957000)
            return (null, "date_serial_out_of_range");
        if (!date1904 && Math.Floor(n) == 60)
            return ("1900-02-29" + (n % 1 == 0 ? "" : ";fraction=" + (n % 1).ToString("R", CultureInfo.InvariantCulture)), "fictional_1900_leap_day; no real Gregorian date");
        try
        {
            var origin = date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31);
            double days = date1904 || n < 60 ? n : n - 1;
            return (Iso(origin.AddDays(days)), date1904 ? "date_serial_1904; no timezone" : "date_serial_1900; no timezone");
        }
        catch (ArgumentOutOfRangeException) { return (null, "date_serial_out_of_range"); }
    }
    public Dictionary<string, StoredCell> Selected(string sheet, string range, CancellationToken ct)
    {
        var rect = Rectangle(range);
        var result = new Dictionary<string, StoredCell>();
        int characters = 0;
        foreach (var row in Rows(sheet, ct, rect.R1, rect.R2, Enumerable.Range(rect.C1, rect.C2 - rect.C1 + 1).ToHashSet()))
        {
            foreach (var cell in row.Cells)
            {
                int col = Address(cell.Address).Col;
                if (col >= rect.C1 && col <= rect.C2)
                {
                    characters += (cell.RawValue?.Length ?? 0) + (cell.Value?.Length ?? 0) + (cell.Formula?.Length ?? 0);
                    if (characters > 4000000)
                        throw new FoliraException("selection_limit", "Selected cell strings exceed the 4-million-character materialization budget.", "Request smaller ranges.");
                    result[cell.Address] = cell;
                }
            }
        }
        return result;
    }
    // Every stored cell inside the selections, keyed by sheet and address; blanks are absent.
    Dictionary<(string Sheet, string Address), StoredCell> SelectedCells(RangeSelection[] selections, CancellationToken ct)
    {
        var selected = new Dictionary<(string Sheet, string Address), StoredCell>();
        int characters = 0;
        foreach (var group in selections.GroupBy(s => s.Sheet, StringComparer.Ordinal))
        {
            if (string.IsNullOrWhiteSpace(group.Key) || group.Key.Length > 128)
                throw new InputException("Each selection needs a sheet name of 1..128 characters.");
            var rectangles = group.Select(g => Rectangle(g.Range)).ToArray();
            var columns = rectangles.SelectMany(r => Enumerable.Range(r.C1, r.C2 - r.C1 + 1)).ToHashSet();
            foreach (var row in Rows(group.Key, ct, rectangles.Min(r => r.R1), rectangles.Max(r => r.R2), columns))
                foreach (var cell in row.Cells)
                {
                    int col = Address(cell.Address).Col;
                    if (!rectangles.Any(r => row.Row >= r.R1 && row.Row <= r.R2 && col >= r.C1 && col <= r.C2))
                        continue;
                    characters += (cell.RawValue?.Length ?? 0) + (cell.Value?.Length ?? 0) + (cell.Formula?.Length ?? 0);
                    if (characters > 4000000)
                        throw new FoliraException("selection_limit", "Selected cell strings exceed the 4-million-character materialization budget.", "Request smaller ranges.");
                    selected[(group.Key, cell.Address)] = cell;
                }
        }
        return selected;
    }
    public IEnumerable<object> Ranges(RangeSelection[] selections, CancellationToken ct, string format = "detailed", bool skipBlanks = false, int? maxTextChars = null)
    {
        ValidateRangeOptions(selections, format);
        selections = WithSheets(selections);
        if (format == "table")
        {
            foreach (var row in TableRows(selections, ct, skipBlanks, maxTextChars))
                yield return row;
            yield break;
        }
        var selected = SelectedCells(selections, ct);
        for (int i = 0; i < selections.Length; i++)
        {
            var s = selections[i];
            var rect = Rectangle(s.Range);
            for (int row = rect.R1; row <= rect.R2; row++)
                for (int col = rect.C1; col <= rect.C2; col++)
                {
                    string address = Column(col) + row;
                    var cell = selected.GetValueOrDefault((s.Sheet!, address)) ?? Blank(address) with { RowHidden = IsHidden(s.Sheet!, row) };
                    if (skipBlanks && cell.ValueType == "blank" && cell.FormulaType is null)
                        continue;
                    yield return format == "compact" ? new { selection = i, cell = CompactCell(cell) } : (object)new
                    {
                        selection = i,
                        sheet = s.Sheet,
                        locator = Sheet(s.Sheet!).Part + "#" + address,
                        cell
                    };
                }
        }
    }
    void ValidateRangeOptions(RangeSelection[] selections, string format)
    {
        if (format is not ("compact" or "detailed" or "table")) throw new InputException("format must be compact, detailed or table.");
        if (selections is null || selections.Any(s => s is null) || selections.Length is < 1 or > 8 || selections.Sum(s => { var x = Rectangle(s.Range); return (x.C2 - x.C1 + 1) * (x.R2 - x.R1 + 1); }) > 20000)
            throw new InputException("ranges: 1..8 selections covering at most 20000 cells in total.");
    }
    // Only what reading this result needs: how to rebuild locators, the date system when it is
    // not the default 1900, and the table columns/format legend. Field semantics are in
    // docs/TOOLS.md and the server instructions.
    public object RangeMetadata(RangeSelection[] selections, string format, bool skipBlanks, CancellationToken ct = default)
    {
        ValidateRangeOptions(selections, format);
        selections = WithSheets(selections);
        var metadata = new Dictionary<string, object?>
        {
            ["selections"] = selections.Select(s => new { locatorPrefix = Sheet(s.Sheet!).Part + "#" }).ToArray()
        };
        if (Date1904) metadata["dateSystem"] = "1904";
        if (delimited is not null) metadata["csv"] = delimited.Dialect;
        if (format == "table") metadata["table"] = TableMetadata(selections, ct);
        return metadata;
    }

    Dictionary<string, object?> CompactCell(StoredCell cell)
    {
        var result = new Dictionary<string, object?> { ["Address"] = cell.Address, ["ValueType"] = cell.ValueType };
        void Add(string name, object? value) { if (value is not null) result.Add(name, value); }
        Add("Value", cell.Value);
        Add("Image", cell.Image);
        if (cell.RawValue != cell.Value)
        {
            if (cell.RawValue is null) result.Add("RawValueAbsent", true); else result.Add("RawValue", cell.RawValue);
        }
        Add("Formula", cell.Formula); Add("FormulaType", cell.FormulaType); Add("FormulaReference", cell.FormulaReference); Add("SharedFormulaIndex", cell.SharedFormulaIndex);
        // A CSV field has no number format to be absent.
        if (cell.NumberFormat is null) { if (delimited is null) result.Add("NumberFormatAbsent", true); }
        else if (cell.NumberFormat != "General") result.Add("NumberFormat", cell.NumberFormat);
        Add("Interpretation", cell.Interpretation);
        if (cell.InterpretationStatus != "numeric; display formatting not applied") Add("InterpretationStatus", cell.InterpretationStatus);
        Add("DerivedFormula", cell.DerivedFormula); Add("DerivedFormulaStatus", cell.DerivedFormulaStatus);
        Add("FillColor", cell.FillColor);
        if (cell.RowHidden) result.Add("RowHidden", true);
        return result;
    }
    public void Dispose() => package?.Dispose();
}
