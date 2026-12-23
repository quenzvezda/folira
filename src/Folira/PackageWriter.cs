using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Folira;

// Small explicit OpenXML authoring subset. Unknown package parts or editing constructs
// are refused before transformation; untouched supported entries retain their bytes.
public static partial class PackageWriter
{
    static readonly XNamespace S = ReadingPackage.S, W = ReadingPackage.W, R = ReadingPackage.R, P = ReadingPackage.P;
    static readonly XNamespace C = "http://schemas.openxmlformats.org/package/2006/content-types";
    static readonly XNamespace A = ReadingPackage.A, WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    const string Relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    static string N(double value) => value.ToString(CultureInfo.InvariantCulture);
    static XElement E(XNamespace ns, string name, params object?[] content) => new(ns + name, content);
    static XAttribute Attr(XNamespace ns, string name, object value) => new(ns + name, value);
    static void Require(bool condition, string message) { if (!condition) throw new InputException(message); }
    const int MaxRowHeights = 1000;
    const double MaxRowHeight = 409;
    // The row element for a row number, created in row order when the sheet has none.
    static XElement SheetRow(XElement data, int number)
    {
        var row = data.Elements(S + "row").SingleOrDefault(r => (int?)r.Attribute("r") == number);
        if (row is not null) return row;
        row = E(S, "row", new XAttribute("r", number));
        var next = data.Elements(S + "row").FirstOrDefault(r => (int?)r.Attribute("r") > number);
        if (next is null) data.Add(row); else next.AddBeforeSelf(row);
        return row;
    }
    static void Refuse(string message) => throw new FoliraException("unsupported_edit", message, "Nothing was written. Make this change in Excel or Word, or in a copy without the named content; the read tools still work on this file.");
    static void Text(string? text) { ReadingPackage.TextBound(text); if (text is not null && text.Any(c => c < 32 && c is not ('\t' or '\n' or '\r'))) throw new InputException("Text contains a control character; only tab, line feed and carriage return are allowed."); }
    static void Preset(string preset) => Require(preset is "plain" or "report" or "compact", "preset must be plain, report or compact.");
    static Dictionary<string, byte[]> Package(string? source, bool workbook)
    {
        if (source is null) return [];
        using var zip = ReadingPackage.Open(source);
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long aggregate = 0;
        foreach (var entry in zip.Entries)
        {
            // Editing materializes a deliberately smaller package subset than reading.
            if (entry.Length > 16_000_000 || (aggregate += entry.Length) > 64_000_000) Refuse("Editing is limited to 64 MB expanded packages and 16 MB per part.");
            string n = entry.FullName;
            bool common = n is "[Content_Types].xml" or "_rels/.rels" || Regex.IsMatch(n, @"^docProps/(core|app)\.xml$");
            bool allowed = workbook
                ? Regex.IsMatch(n, @"^xl/(workbook\.xml|_rels/workbook\.xml\.rels|styles\.xml|sharedStrings\.xml|theme/theme[0-9]+\.xml|worksheets/sheet[0-9]+\.xml|worksheets/_rels/sheet[0-9]+\.xml\.rels|tables/table[0-9]+\.xml|calcChain\.xml)$")
                : Regex.IsMatch(n, @"^word/(document\.xml|_rels/document\.xml\.rels|styles\.xml|numbering\.xml|settings\.xml|fontTable\.xml|webSettings\.xml|theme/theme[0-9]+\.xml|header[0-9]+\.xml|footer[0-9]+\.xml|media/[A-Za-z0-9_-]+\.(png|jpg|jpeg))$");
            if (!common && !allowed) Refuse("Unsupported package part: " + n);
            using var input = entry.Open(); using var output = new MemoryStream(); input.CopyTo(output); result.Add(n, output.ToArray());
        }
        foreach (var (name, bytes) in result.Where(p => p.Key.EndsWith(".rels")))
        {
            var xml = Xml(bytes);
            if (xml.Root?.Name != P + "Relationships") Refuse("Unsupported relationships namespace.");
            foreach (var rel in xml.Root!.Elements())
            {
                if (ExternalWordHyperlink(name, rel, workbook)) continue;
                if (rel.Name != P + "Relationship" || (string?)rel.Attribute("TargetMode") == "External") Refuse("External or unknown relationships are outside the validated editing subset.");
                string type = ((string?)rel.Attribute("Type") ?? "").Split('/').Last();
                if (type == "core-properties" ? (string?)rel.Attribute("Type") != "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" : (string?)rel.Attribute("Type") != Relationship + type) Refuse("Unrecognized relationship namespace.");
                if (!(workbook ? new[] { "officeDocument", "core-properties", "extended-properties", "worksheet", "styles", "sharedStrings", "theme", "table", "calcChain" } : new[] { "officeDocument", "core-properties", "extended-properties", "styles", "numbering", "settings", "fontTable", "webSettings", "theme", "image", "header", "footer" }).Contains(type)) Refuse("Unsupported relationship type: " + type);
                string owner = name == "_rels/.rels" ? "" : name.Replace("/_rels/", "/")[..^5];
                string target = ReadingPackage.Resolve(owner, rel);
                if (!result.ContainsKey(target)) Refuse("Relationship refers to an absent or unsupported part.");
            }
        }
        var types = Get(result, "[Content_Types].xml");
        if (types.Root?.Name != C + "Types") Refuse("Unsupported content-types namespace.");
        var knownTypes = new HashSet<string>(StringComparer.Ordinal) {
            "application/vnd.openxmlformats-package.relationships+xml", "application/xml",
            "application/vnd.openxmlformats-package.core-properties+xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml", "application/vnd.openxmlformats-officedocument.theme+xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml", "image/png", "image/jpeg"
        };
        string main = workbook ? "xl/workbook.xml" : "word/document.xml";
        string mainType = workbook ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        if (types.Root!.Elements(C + "Override").Count(t => (string?)t.Attribute("PartName") == "/" + main && (string?)t.Attribute("ContentType") == mainType) != 1) Refuse("Missing or unsupported main content type.");
        var rootRelationships = Get(result, "_rels/.rels").Root!;
        if (rootRelationships.Elements().Count(r => (string?)r.Attribute("Type") == Relationship + "officeDocument" && ReadingPackage.Resolve("", r) == main) != 1) Refuse("Missing or ambiguous main document relationship.");
        foreach (var type in types.Root!.Elements())
        {
            if (type.Name != C + "Default" && type.Name != C + "Override" || !knownTypes.Contains((string?)type.Attribute("ContentType") ?? "")) Refuse("Unsupported content type (including macro-enabled/custom content).");
            if (type.Name == C + "Override" && !result.ContainsKey(((string?)type.Attribute("PartName") ?? "").TrimStart('/'))) Refuse("Content type references an absent part.");
        }
        return result;
    }
    static XDocument Xml(byte[] bytes) { using var stream = new MemoryStream(bytes); using var reader = ReadingPackage.Reader(stream); return XDocument.Load(reader); }
    static XDocument Get(Dictionary<string, byte[]> parts, string name) => Xml(parts.TryGetValue(name, out var value) ? value : throw new InvalidDataException("Required part absent"));
    static void Put(Dictionary<string, byte[]> parts, string name, XDocument xml) { using var stream = new MemoryStream(); xml.Save(stream); parts[name] = stream.ToArray(); }
    static XDocument Doc(XElement root) => new(new XDeclaration("1.0", "utf-8", "yes"), root);
    static void Save(string output, Dictionary<string, byte[]> parts)
    {
        Require(parts.Count <= 256 && parts.Values.Sum(v => (long)v.Length) <= 64_000_000, "Output package exceeds creation bounds");
        using var stream = new FileStream(output, FileMode.CreateNew, FileAccess.Write, FileShare.None);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Create, true))
            foreach (var pair in parts) { using var entry = zip.CreateEntry(pair.Key, CompressionLevel.Optimal).Open(); entry.Write(pair.Value); }
        stream.Flush(true);
    }
    static void Base(Dictionary<string, byte[]> parts, string main, string contentType)
    {
        Put(parts, "[Content_Types].xml", Doc(E(C, "Types", E(C, "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")), E(C, "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")), E(C, "Override", new XAttribute("PartName", "/" + main), new XAttribute("ContentType", contentType)))));
        Put(parts, "_rels/.rels", Doc(E(P, "Relationships", Rel("rId1", "officeDocument", main))));
    }
    static XElement Rel(string id, string type, string target) => E(P, "Relationship", new XAttribute("Id", id), new XAttribute("Type", Relationship + type), new XAttribute("Target", target));
    static string AddRel(XDocument rels, string type, string target)
    {
        var found = rels.Root!.Elements().FirstOrDefault(e => (string?)e.Attribute("Type") == Relationship + type && (string?)e.Attribute("Target") == target);
        if (found is not null) return (string)found.Attribute("Id")!;
        string id; int i = 1; do { id = "folira" + i++; } while (rels.Root.Elements().Any(e => (string?)e.Attribute("Id") == id));
        rels.Root.Add(Rel(id, type, target)); return id;
    }
    static void Content(Dictionary<string, byte[]> parts, string name, string type)
    {
        var ct = Get(parts, "[Content_Types].xml");
        if (!ct.Root!.Elements(C + "Override").Any(e => (string?)e.Attribute("PartName") == "/" + name)) ct.Root.Add(E(C, "Override", new XAttribute("PartName", "/" + name), new XAttribute("ContentType", type)));
        Put(parts, "[Content_Types].xml", ct);
    }
    static void Known(XElement root, XNamespace ns, string names)
    {
        var allowed = names.Split(' ').ToHashSet(StringComparer.Ordinal);
        if (root.DescendantsAndSelf().Any(e => e.Name.Namespace != ns || !allowed.Contains(e.Name.LocalName))) Refuse("Unsupported editing element in " + root.Name.LocalName + ".");
    }
    public static IReadOnlyList<string> Workbook(string? source, string output, WorkbookInput input, bool edit)
    {
        ArgumentNullException.ThrowIfNull(input); Preset(input.preset);
        Require(input.sheets is { Length: > 0 and <= 20 }, "Supply 1..20 sheets");
        Require(input.sheets.Sum(s => s.cells?.Length ?? 10001) <= 10000 && input.sheets.Select(s => s.name).Distinct(StringComparer.OrdinalIgnoreCase).Count() == input.sheets.Length, "At most10000 cells and unique sheet names");
        Require(input.sheets.Sum(s => s.tables?.Length ?? 0) <= 32, "At most32 tables");
        Require(input.sheets.SelectMany(s => s.cells ?? []).Sum(c => (long)(c.text?.Length ?? 0) + (c.formula?.Length ?? 0) + (c.style?.numberFormat?.Length ?? 0) + (c.style?.font?.Length ?? 0)) <= 1_000_000, "Workbook request text/formulas/style strings max1million characters");
        foreach (var c in input.sheets.SelectMany(s => s.cells ?? []))
            Require((c.text?.Length ?? 0) <= 32767 && (c.formula?.Length ?? 0) <= 8192, "Excel cell text max32767 and formulas max8192 characters");
        var parts = WorkbookPackage(source);
        var original = new Dictionary<string, byte[]>(parts, StringComparer.Ordinal);
        if (source is null)
        {
            Base(parts, "xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
            Put(parts, "xl/workbook.xml", Doc(E(S, "workbook", new XAttribute(XNamespace.Xmlns + "r", R), E(S, "sheets"), E(S, "calcPr", new XAttribute("calcId", "0"), new XAttribute("fullCalcOnLoad", "1")))));
            Put(parts, "xl/_rels/workbook.xml.rels", Doc(E(P, "Relationships")));
        }
        var workbook = Get(parts, "xl/workbook.xml");
        ValidateWorkbookForEdit(workbook);
        var rels = Get(parts, "xl/_rels/workbook.xml.rels");
        // Array/data-table/attributed formulas cannot safely be changed as individual cells.
        // Well-formed shared groups whose follower text is derivable stay, untouched (see RefuseTouched).
        // Other worksheet content is carried unchanged (see WorkbookEditing.cs).
        foreach (var name in WorksheetParts(parts))
            ValidateWorksheetForEdit(Get(parts, name));
        if (parts.ContainsKey("xl/styles.xml") && Get(parts, "xl/styles.xml").Root?.Name != S + "styleSheet") Refuse("Styles part is outside the transitional SpreadsheetML namespace.");
        var styles = new WorkbookStyles(parts, rels, input.preset);
        bool formulasChanged = false, inlineText = false, validations = false;
        int sharedStringDelta = 0;
        int sheetIndex = 1, tableIndex = 1;
        while (parts.ContainsKey($"xl/worksheets/sheet{sheetIndex}.xml")) sheetIndex++;
        while (parts.ContainsKey($"xl/tables/table{tableIndex}.xml")) tableIndex++;
        // Excel renumbers table parts on save but keeps table ids, so part number and id are independent.
        var existingTables = parts.Where(p => p.Key.StartsWith("xl/tables/") && p.Key.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).Select(p => Xml(p.Value).Root!).ToArray();
        int nextTableId = existingTables.Select(t => int.TryParse((string?)t.Attribute("id"), out int v) ? v : 0).DefaultIfEmpty().Max() + 1;
        var allTableNames = existingTables.SelectMany(t => new[] { (string?)t.Attribute("name"), (string?)t.Attribute("displayName") }).Where(n => n is not null).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var request in input.sheets)
        {
            Require(!string.IsNullOrWhiteSpace(request.name) && request.name.Length <= 31 && !Regex.IsMatch(request.name, @"[\[\]:*?/\\]") && !request.name.StartsWith('\'') && !request.name.EndsWith('\''), "Invalid sheet name");
            Require(request.freezeRows is >= 0 and <= 1000 && request.freezeColumns is >= 0 and <= 100, "Freeze bounds");
            Require(request.cells is not null && request.cells.Select(c => c.address).Distinct(StringComparer.Ordinal).Count() == request.cells.Length, "Unique cell addresses required");
            var entry = workbook.Root!.Element(S + "sheets")!.Elements(S + "sheet").SingleOrDefault(s => (string?)s.Attribute("name") == request.name);
            // Excel sheet names are case-insensitive: a case variant would be a duplicate sheet.
            if (entry is null && workbook.Root.Element(S + "sheets")!.Elements(S + "sheet").FirstOrDefault(s => string.Equals((string?)s.Attribute("name"), request.name, StringComparison.OrdinalIgnoreCase)) is { } variant)
                Refuse("Sheet '" + request.name + "' differs only by case from existing sheet '" + (string?)variant.Attribute("name") + "'; Excel sheet names are case-insensitive, so use the existing name exactly.");
            string part;
            XDocument sheet;
            if (entry is null)
            {
                if (edit) Refuse("Targeted editing requires an existing sheet with exact name.");
                part = $"xl/worksheets/sheet{sheetIndex++}.xml";
                string relation = AddRel(rels, "worksheet", part[3..]);
                int id = workbook.Descendants(S + "sheet").Select(s => (int)s.Attribute("sheetId")!).DefaultIfEmpty().Max() + 1;
                workbook.Root.Element(S + "sheets")!.Add(E(S, "sheet", new XAttribute("name", request.name), new XAttribute("sheetId", id), new XAttribute(R + "id", relation)));
                sheet = Doc(E(S, "worksheet", new XAttribute(XNamespace.Xmlns + "r", R), E(S, "sheetViews", E(S, "sheetView", new XAttribute("workbookViewId", 0))), E(S, "sheetFormatPr", new XAttribute("defaultRowHeight", input.preset == "compact" ? 13 : 16)), E(S, "sheetData")));
                Content(parts, part, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
            }
            else
            {
                string id = (string)entry.Attribute(R + "id")!;
                var relation = rels.Root!.Elements().Single(r => (string?)r.Attribute("Id") == id);
                if (RelationshipKind(relation) != "worksheet") Refuse("Sheet '" + request.name + "' is a chart or dialog sheet; only worksheets are editable.");
                part = ReadingPackage.Resolve("xl/workbook.xml", relation);
                sheet = Get(parts, part);
            }
            var data = sheet.Root!.Element(S + "sheetData") ?? throw new InvalidDataException("Worksheet without sheetData");
            int sharedBefore = SharedStringReferences(sheet);
            RefuseUnsafeTargets(parts, part, sheet, request.cells!);
            validations |= sheet.Root.Element(S + "dataValidations") is not null || sheet.Descendants().Any(e => e.Name.LocalName == "dataValidations");
            SharedFormulaEditing.RefuseTouched(sheet, request.cells!.Select(c => c.address));
            foreach (var cell in request.cells!)
            {
                var address = ReadingPackage.Address(cell.address); Text(cell.text); Text(cell.formula);
                Require((cell.text is null ? 0 : 1) + (cell.number is null ? 0 : 1) + (cell.boolean is null ? 0 : 1) + (cell.formula is null ? 0 : 1) <= 1, "Cell may contain exactly one value kind");
                if (cell.number is not null) Require(double.IsFinite(cell.number.Value), "Finite numbers required");
                Require(!cell.clear || cell.text is null && cell.number is null && cell.boolean is null && cell.formula is null, "clear cannot accompany value");
                string? formula = cell.formula is not null && cell.formula.StartsWith('=') ? cell.formula[1..] : cell.formula;
                if (formula is not null) Require(formula.Length > 0 && !formula.StartsWith('='), "Formula requires an expression with at most one optional leading equals");
                var row = SheetRow(data, address.Row);
                var existing = row.Elements(S + "c").SingleOrDefault(c => (string?)c.Attribute("r") == cell.address);
                if (HasValue(cell)) { formulasChanged |= formula is not null || existing?.Element(S + "f") is not null; inlineText |= cell.text is not null; }
                if (existing is null) WidenSpans(row, address.Col);
                if (cell.style is not null && existing?.Attribute("s") is null &&
                    (row.Attribute("s") is not null || sheet.Root.Element(S + "cols")?.Elements(S + "col").Any(c => c.Attribute("style") is not null && (int)c.Attribute("min")! <= address.Col && (int)c.Attribute("max")! >= address.Col) == true))
                    Refuse("Style overlays on cells inheriting row/column styles are outside validated support; value-only edits preserve inheritance.");
                int oldStyle = (int?)existing?.Attribute("s") ?? 0;
                var result = existing is null ? E(S, "c", new XAttribute("r", cell.address)) : new XElement(existing);
                if (cell.clear || cell.text is not null || cell.number is not null || cell.boolean is not null || cell.formula is not null)
                {
                    result.RemoveNodes(); result.Attribute("t")?.Remove();
                    if (cell.text is not null) { result.SetAttributeValue("t", "inlineStr"); result.Add(E(S, "is", E(S, "t", new XAttribute(XNamespace.Xml + "space", "preserve"), cell.text))); }
                    if (cell.number is not null) result.Add(E(S, "v", N(cell.number.Value)));
                    if (cell.boolean is not null) { result.SetAttributeValue("t", "b"); result.Add(E(S, "v", cell.boolean.Value ? "1" : "0")); }
                    if (formula is not null) result.Add(E(S, "f", formula));
                }
                if (cell.style is not null || source is null) result.SetAttributeValue("s", styles.Style(cell.style, oldStyle, source is null && address.Row == 1, source is null));
                else if (existing is null && InheritedStyle(sheet.Root, row, address.Col) is string inherited) result.SetAttributeValue("s", inherited);
                if (existing is not null) existing.ReplaceWith(result); else { var next = row.Elements(S + "c").FirstOrDefault(c => ReadingPackage.Address((string)c.Attribute("r")!).Col > address.Col); if (next is null) row.Add(result); else next.AddBeforeSelf(result); }
            }
            if (request.columns is not null)
            {
                Require(request.columns.Length <= 256 && request.columns.Select(c => c.column).Distinct().Count() == request.columns.Length, "Unique columns max256");
                var cols = sheet.Root.Element(S + "cols");
                if (cols is null) { cols = E(S, "cols"); data.AddBeforeSelf(cols); }
                foreach (var column in request.columns)
                {
                    Require(column.column is > 0 and <= 16384 && column.width is >= 1 and <= 255, "Column bounds");
                    var overlaps = cols.Elements(S + "col").Where(c => (int)c.Attribute("min")! <= column.column && (int)c.Attribute("max")! >= column.column).ToArray();
                    Require(overlaps.Length <= 1, "Ambiguous overlapping column definitions cannot be changed safely");
                    var replacement = overlaps.Length == 0 ? E(S, "col") : new XElement(overlaps[0]);
                    foreach (var overlap in overlaps)
                    {
                        int min = (int)overlap.Attribute("min")!, max = (int)overlap.Attribute("max")!;
                        if (min < column.column) { var left = new XElement(overlap); left.SetAttributeValue("max", column.column - 1); overlap.AddBeforeSelf(left); }
                        if (max > column.column) { var right = new XElement(overlap); right.SetAttributeValue("min", column.column + 1); overlap.AddAfterSelf(right); }
                        overlap.Remove();
                    }
                    replacement.SetAttributeValue("min", column.column); replacement.SetAttributeValue("max", column.column); replacement.SetAttributeValue("width", N(column.width)); replacement.SetAttributeValue("customWidth", 1); cols.Add(replacement);
                }
                cols.ReplaceNodes(cols.Elements().OrderBy(c => (int)c.Attribute("min")!).ToArray());
            }
            if (request.rows is not null)
            {
                Require(request.rows.Length <= MaxRowHeights && request.rows.Select(r => r.row).Distinct().Count() == request.rows.Length, "rows: at most " + MaxRowHeights + " entries per sheet, each row number once.");
                foreach (var height in request.rows)
                {
                    Require(height.row is > 0 and <= 1_048_576, "rows[].row must be 1..1048576.");
                    Require(double.IsFinite(height.height) && height.height is > 0 and <= MaxRowHeight, "rows[].height must be greater than 0 and at most " + N(MaxRowHeight) + " points.");
                    // A custom height on the row element only; its cells, style and other attributes are kept.
                    var row = SheetRow(data, height.row);
                    row.SetAttributeValue("ht", N(height.height));
                    row.SetAttributeValue("customHeight", 1);
                }
            }
            // Zero leaves existing view unchanged on edits; positive values replace pane only.
            if (request.freezeRows > 0 || request.freezeColumns > 0)
            {
                var views = sheet.Root.Element(S + "sheetViews"); if (views is null) { views = E(S, "sheetViews", E(S, "sheetView", new XAttribute("workbookViewId", 0))); InsertOrdered(sheet.Root, views); }
                var view = views.Element(S + "sheetView")!; view.Elements(S + "pane").Remove(); view.Elements(S + "selection").Remove();
                string pane = request.freezeColumns > 0 ? request.freezeRows > 0 ? "bottomRight" : "topRight" : "bottomLeft";
                view.AddFirst(E(S, "pane", request.freezeColumns > 0 ? new XAttribute("xSplit", request.freezeColumns) : null, request.freezeRows > 0 ? new XAttribute("ySplit", request.freezeRows) : null, new XAttribute("topLeftCell", ReadingPackage.Column(request.freezeColumns + 1) + (request.freezeRows + 1)), new XAttribute("activePane", pane), new XAttribute("state", "frozen")));
            }
            var tableRelationshipsName = ReadingPackage.Rels(part);
            var tableRels = parts.ContainsKey(tableRelationshipsName) ? Get(parts, tableRelationshipsName) : Doc(E(P, "Relationships"));
            ApplyRules(sheet, request, styles, tableRels, (string?)workbook.Root!.Element(S + "workbookPr")?.Attribute("date1904") is "1" or "true");
            foreach (var table in request.tables ?? [])
            {
                Require(Regex.IsMatch(table.name, @"^[A-Za-z_][A-Za-z0-9_]{0,63}$") && !Regex.IsMatch(table.name, @"^[A-Za-z]{1,3}[0-9]+$") && allTableNames.Add(table.name), "Unique non-cell table name required");
                var rect = ReadingPackage.Rectangle(table.range); Require(rect.R2 > rect.R1, "Table needs header and data");
                foreach (var existingPart in parts.Where(p => p.Key.StartsWith("xl/tables/")))
                {
                    var old = Xml(existingPart.Value).Root!;
                    if (tableRels.Root!.Elements().Any(r => ReadingPackage.Resolve(part, r) == existingPart.Key))
                    { var r = ReadingPackage.Rectangle((string)old.Attribute("ref")!); Require(rect.C2 < r.C1 || rect.C1 > r.C2 || rect.R2 < r.R1 || rect.R1 > r.R2, "Tables must not overlap"); }
                }
                var headers = new List<string>();
                for (int c = rect.C1; c <= rect.C2; c++)
                {
                    var header = data.Descendants(S + "c").SingleOrDefault(x => (string?)x.Attribute("r") == ReadingPackage.Column(c) + rect.R1);
                    string? text = header?.Element(S + "is")?.Value;
                    Require(!string.IsNullOrWhiteSpace(text) && text.Length <= 255 && !headers.Contains(text, StringComparer.OrdinalIgnoreCase), "Table headers must be unique inline strings max255"); headers.Add(text!);
                }
                int ti = tableIndex++; string tablePart = $"xl/tables/table{ti}.xml";
                Put(parts, tablePart, Doc(E(S, "table", new XAttribute("id", nextTableId++), new XAttribute("name", table.name), new XAttribute("displayName", table.name), new XAttribute("ref", table.range), new XAttribute("totalsRowShown", 0), E(S, "autoFilter", new XAttribute("ref", table.range)), E(S, "tableColumns", new XAttribute("count", headers.Count), headers.Select((h, i) => E(S, "tableColumn", new XAttribute("id", i + 1), new XAttribute("name", h)))), E(S, "tableStyleInfo", new XAttribute("name", input.preset == "plain" ? "TableStyleLight1" : "TableStyleMedium2"), new XAttribute("showFirstColumn", 0), new XAttribute("showLastColumn", 0), new XAttribute("showRowStripes", 1), new XAttribute("showColumnStripes", 0)))));
                Content(parts, tablePart, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
                string tid = AddRel(tableRels, "table", "../tables/table" + ti + ".xml");
                var tableParts = sheet.Root.Element(S + "tableParts"); if (tableParts is null) { tableParts = E(S, "tableParts"); InsertOrdered(sheet.Root, tableParts); }
                tableParts.Add(E(S, "tablePart", new XAttribute(R + "id", tid))); tableParts.SetAttributeValue("count", tableParts.Elements().Count());
            }
            if (tableRels.Root!.HasElements) Put(parts, tableRelationshipsName, tableRels);
            UpdateDimension(sheet, request.cells!.Where(HasValue).Select(c => c.address));
            sharedStringDelta += SharedStringReferences(sheet) - sharedBefore;
            PutCompact(parts, part, sheet);
        }
        // A calculation chain listing a cell without a formula makes Excel repair the file, so
        // it is removed when formulas are added or removed; Excel rebuilds it on recalculation.
        bool chainRemoved = formulasChanged && parts.ContainsKey("xl/calcChain.xml");
        if (formulasChanged) RemoveCalculationChain(parts, rels);
        AdjustSharedStringCount(parts, rels, sharedStringDelta);
        styles.Save(); Put(parts, "xl/workbook.xml", workbook); Put(parts, "xl/_rels/workbook.xml.rels", rels);
        RestoreUnchangedParts(original, parts);
        Save(output, parts);
        return source is null ? [] : CarriedContentNotes(parts, chainRemoved, inlineText && parts.Keys.Any(n => n.EndsWith("sharedStrings.xml", StringComparison.OrdinalIgnoreCase)), validations);
    }

    // Returns the cells whose stored result changed, as Sheet!A1.
    public static List<string> TransferCalculation(string staged, string calculated)
    {
        using var original = ReadingPackage.Open(staged);
        using var fresh = ReadingPackage.Open(calculated);
        Dictionary<string, string> Sheets(ZipArchive zip)
        {
            var workbook = ReadingPackage.Load(zip, "xl/workbook.xml");
            var rels = ReadingPackage.Relationships(zip, "xl/workbook.xml");
            return workbook.Descendants(S + "sheet").ToDictionary(e => (string)e.Attribute("name")!, e => ReadingPackage.Resolve("xl/workbook.xml", rels.Single(r => (string?)r.Attribute("Id") == (string?)e.Attribute(R + "id"))));
        }
        var originalBook = ReadingPackage.Load(original, "xl/workbook.xml"); var freshBook = ReadingPackage.Load(fresh, "xl/workbook.xml");
        if (((bool?)originalBook.Root!.Element(S + "workbookPr")?.Attribute("date1904") ?? false) != ((bool?)freshBook.Root!.Element(S + "workbookPr")?.Attribute("date1904") ?? false)) Refuse("Native calculation changed workbook date system.");
        var originalIdentity = originalBook.Descendants(S + "sheet").Select(e => ((string)e.Attribute("name")!, (string?)e.Attribute("sheetId"), (string?)e.Attribute("state") ?? "visible")).ToArray();
        var freshIdentity = freshBook.Descendants(S + "sheet").Select(e => ((string)e.Attribute("name")!, (string?)e.Attribute("sheetId"), (string?)e.Attribute("state") ?? "visible")).ToArray();
        if (!originalIdentity.SequenceEqual(freshIdentity)) Refuse("Native calculation changed sheet identity or order.");
        var a = Sheets(original); var b = Sheets(fresh);
        Require(a.Keys.ToHashSet().SetEquals(b.Keys), "Calculation changed sheet topology");
        var linkedNames = originalBook.Descendants(S + "definedName").Where(n => WorkbookLinks.InFormula(n.Value)).Select(n => (string?)n.Attribute("name") ?? "").Where(n => n.Length > 0).ToArray();
        bool Linked(string formula) => WorkbookLinks.InFormula(formula) || linkedNames.Any(n => Regex.IsMatch(formula, @"(?<![\w.])" + Regex.Escape(n) + @"(?![\w.(])", RegexOptions.IgnoreCase));
        var recalculated = new List<string>();
        var updates = new Dictionary<string, XDocument>();
        foreach (var pair in a)
        {
            var before = ReadingPackage.Load(original, pair.Value); var after = ReadingPackage.Load(fresh, b[pair.Key]);
            var formulas = before.Descendants(S + "c").Where(c => c.Element(S + "f") is not null).ToDictionary(c => (string)c.Attribute("r")!);
            var results = after.Descendants(S + "c").Where(c => c.Element(S + "f") is not null).ToDictionary(c => (string)c.Attribute("r")!);
            if (!formulas.Keys.ToHashSet().SetEquals(results.Keys)) Refuse("Native calculation changed formula topology; cache transplant refused.");
            // Shared groups may be regrouped by Excel; compare effective (derived) formula text.
            var expectedFormulas = SharedFormulaEditing.EffectiveFormulas(before); var savedFormulas = SharedFormulaEditing.EffectiveFormulas(after);
            // Sheets whose caches are already current keep their original bytes.
            bool changed = false;
            foreach (var cell in formulas)
            {
                var calculatedCell = results[cell.Key];
                if (expectedFormulas[cell.Key] is not string expected || !string.Equals(expected, savedFormulas[cell.Key], StringComparison.Ordinal)) Refuse("Native calculation changed formula structure (including dynamic arrays/spills); scalar cache transplant refused.");
                string? type = (string?)calculatedCell.Attribute("t");
                if (type is not (null or "n" or "b" or "e" or "str")) Refuse("Unsupported formula cache type after native calculation.");
                var value = calculatedCell.Element(S + "v"); if (value is null) Refuse("Native calculation did not save a formula cache.");
                // Some functions cannot use the stored values of a linked workbook (SUMIF, INDIRECT);
                // their results, and all that depends on them, would silently become errors.
                if (type == "e" && (string?)cell.Value.Attribute("t") != "e" && Linked(expectedFormulas[cell.Key]!))
                    Refuse("The formula in " + pair.Key + "!" + cell.Key + " reads a linked workbook and cannot be recalculated without it; edit this workbook in Excel.");
                if (cell.Value.Element(S + "v") is { } stored && stored.Value != value!.Value) recalculated.Add(pair.Key + "!" + cell.Key);
                changed |= (string?)cell.Value.Attribute("t") != type || cell.Value.Elements(S + "v").Count() != 1 || cell.Value.Element(S + "v")!.Value != value!.Value;
                cell.Value.SetAttributeValue("t", type); cell.Value.Elements(S + "v").Remove(); cell.Value.Add(new XElement(value!));
            }
            if (changed) updates.Add(pair.Value, before);
        }
        original.Dispose(); fresh.Dispose();
        using var target = ZipFile.Open(staged, ZipArchiveMode.Update);
        foreach (var update in updates) { target.GetEntry(update.Key)!.Delete(); using var output = target.CreateEntry(update.Key).Open(); update.Value.Save(output, SaveOptions.DisableFormatting); }
        return recalculated;
    }

    sealed class WorkbookStyles
    {
        readonly Dictionary<string, byte[]> parts; readonly XDocument document; readonly string preset;
        public WorkbookStyles(Dictionary<string, byte[]> parts, XDocument rels, string preset)
        {
            this.parts = parts; this.preset = preset;
            document = parts.ContainsKey("xl/styles.xml") ? Get(parts, "xl/styles.xml") : Doc(E(S, "styleSheet", E(S, "fonts", new XAttribute("count", 1), E(S, "font", E(S, "sz", new XAttribute("val", 11)), E(S, "name", new XAttribute("val", "Calibri")))), E(S, "fills", new XAttribute("count", 2), E(S, "fill", E(S, "patternFill", new XAttribute("patternType", "none"))), E(S, "fill", E(S, "patternFill", new XAttribute("patternType", "gray125")))), E(S, "borders", new XAttribute("count", 1), E(S, "border", E(S, "left"), E(S, "right"), E(S, "top"), E(S, "bottom"), E(S, "diagonal"))), E(S, "cellStyleXfs", new XAttribute("count", 1), E(S, "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0))), E(S, "cellXfs", new XAttribute("count", 1), E(S, "xf", new XAttribute("numFmtId", 0), new XAttribute("fontId", 0), new XAttribute("fillId", 0), new XAttribute("borderId", 0), new XAttribute("xfId", 0))), E(S, "cellStyles", new XAttribute("count", 1), E(S, "cellStyle", new XAttribute("name", "Normal"), new XAttribute("xfId", 0), new XAttribute("builtinId", 0)))));
            // Styles are always xl/styles.xml here; another location would leave cells pointing
            // at a different part than the one extended, and a second relationship is invalid.
            var existing = rels.Root!.Elements().Where(r => (string?)r.Attribute("Type") == Relationship + "styles").ToArray();
            if (existing.Any(r => ReadingPackage.Resolve("xl/workbook.xml", r) != "xl/styles.xml") || existing.Length > 1) Refuse("The workbook styles part is not the single xl/styles.xml part supported by targeted editing.");
            if (existing.Length == 0) AddRel(rels, "styles", "styles.xml");
            Content(parts, "xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        }
        static readonly string[] order = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
        XElement Collection(string name)
        {
            var node = document.Root!.Element(S + name); if (node is not null) return node;
            node = E(S, name, new XAttribute("count", 0));
            // Insert in schema order so an existing extLst or dxfs stays after new collections.
            var later = document.Root.Elements().FirstOrDefault(e => Array.IndexOf(order, e.Name.LocalName) > Array.IndexOf(order, name));
            if (later is null) document.Root.Add(node); else later.AddBeforeSelf(node); return node;
        }
        int Add(string collection, XElement element)
        {
            var root = Collection(collection); int index = root.Elements().Count();
            var found = root.Elements().Select((e, i) => (e, i)).FirstOrDefault(pair => XNode.DeepEquals(pair.e, element));
            if (found.e is not null) return found.i;
            root.Add(element); root.SetAttributeValue("count", index + 1); return index;
        }
        static string Color(string value) { Require(Regex.IsMatch(value, "^[0-9a-fA-F]{6}$"), "Use six hex RGB digits"); return "FF" + value.ToUpperInvariant(); }
        public int Style(CellStyle? input, int existing, bool header, bool initialize)
        {
            var xfs = Collection("cellXfs").Elements().ToArray(); Require(existing >= 0 && existing < xfs.Length, "Invalid existing cell style");
            var xf = new XElement(xfs[existing]);
            var style = input ?? new CellStyle();
            bool usePreset = input is null || initialize;
            var font = new XElement(Collection("fonts").Elements().ElementAt((int?)xf.Attribute("fontId") ?? 0));
            void Font(string name, object? value) { font.Elements(S + name).Remove(); if (value is not null) font.Add(E(S, name, new XAttribute("val", value))); }
            if (style.font is not null) { Text(style.font); Require(style.font.Length <= 128, "Font name length"); Font("name", style.font); }
            if (style.fontSize is not null || usePreset) { double size = style.fontSize ?? (preset == "compact" ? 10 : 11); Require(size is >= 6 and <= 72, "fontSize must be 6..72."); Font("sz", N(size)); }
            if (style.bold is not null || usePreset) { font.Elements(S + "b").Remove(); if (style.bold ?? (header && preset != "plain")) font.Add(E(S, "b")); }
            if (style.fontColor is not null || usePreset && header && preset == "report") { font.Elements(S + "color").Remove(); font.Add(E(S, "color", new XAttribute("rgb", Color(style.fontColor ?? "FFFFFF")))); }
            xf.SetAttributeValue("fontId", Add("fonts", font)); xf.SetAttributeValue("applyFont", 1);
            if (style.fill is not null || usePreset && header && preset == "report") { xf.SetAttributeValue("fillId", Add("fills", E(S, "fill", E(S, "patternFill", new XAttribute("patternType", "solid"), E(S, "fgColor", new XAttribute("rgb", Color(style.fill ?? "17365D"))), E(S, "bgColor", new XAttribute("indexed", 64)))))); xf.SetAttributeValue("applyFill", 1); }
            if (style.border is not null)
            {
                Require(style.border is "none" or "thin" or "medium", "border must be none, thin or medium.");
                xf.SetAttributeValue("borderId", Add("borders", E(S, "border", new[] { "left", "right", "top", "bottom" }.Select(side => E(S, side, style.border == "none" ? null : new XAttribute("style", style.border), style.border == "none" ? null : E(S, "color", new XAttribute("rgb", "FFB8C4D0")))), E(S, "diagonal")))); xf.SetAttributeValue("applyBorder", 1);
            }
            if (style.numberFormat is not null)
            {
                Text(style.numberFormat); Require(style.numberFormat.Length <= 128, "Number format max128");
                var formats = Collection("numFmts"); var found = formats.Elements().FirstOrDefault(f => (string?)f.Attribute("formatCode") == style.numberFormat);
                int id = found is null ? Math.Max(163, formats.Elements().Select(f => (int)f.Attribute("numFmtId")!).DefaultIfEmpty(163).Max()) + 1 : (int)found.Attribute("numFmtId")!;
                if (found is null) { formats.Add(E(S, "numFmt", new XAttribute("numFmtId", id), new XAttribute("formatCode", style.numberFormat))); formats.SetAttributeValue("count", formats.Elements().Count()); }
                xf.SetAttributeValue("numFmtId", id); xf.SetAttributeValue("applyNumberFormat", 1);
            }
            if (style.horizontal is not null || style.wrap is not null || usePreset)
            {
                var alignment = xf.Element(S + "alignment") ?? E(S, "alignment"); if (alignment.Parent is null) xf.Add(alignment);
                if (style.horizontal is not null) { Require(style.horizontal is "left" or "center" or "right" or "general", "horizontal must be left, center, right or general."); alignment.SetAttributeValue("horizontal", style.horizontal); }
                if (style.wrap is not null || usePreset) alignment.SetAttributeValue("wrapText", (style.wrap ?? preset != "compact") ? 1 : 0);
                xf.SetAttributeValue("applyAlignment", 1);
            }
            return Add("cellXfs", xf);
        }
        public int Dxf(XElement dxf) => Add("dxfs", dxf);
        public void Save() => Put(parts, "xl/styles.xml", document);
    }

    public static void Word(FilePolicy policy, string? source, string output, WordInput? input, WordEdit[]? edits)
    {
        var parts = WordPackage(source);
        if (input is not null) { Preset(input.preset); Require(input.blocks is { Length: <= 1000 } && (input.marginInches is null or >= .25 and <= 3), "Max1000 blocks; margins .25..3 inches"); Text(input.header); Text(input.footer); }
        if (edits is not null) Require(edits.Length is > 0 and <= 1000, "Block edits1..1000");
        if (source is null)
        {
            Base(parts, "word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
            Put(parts, "word/document.xml", Doc(E(W, "document", new XAttribute(XNamespace.Xmlns + "w", W), new XAttribute(XNamespace.Xmlns + "r", R), E(W, "body", E(W, "sectPr", E(W, "pgSz", Attr(W, "w", 11906), Attr(W, "h", 16838)))))));
            Put(parts, "word/_rels/document.xml.rels", Doc(E(P, "Relationships")));
        }
        var doc = Get(parts, "word/document.xml");
        var body = doc.Root!.Element(W + "body") ?? throw new InvalidDataException("No Word body");
        var rels = parts.ContainsKey("word/_rels/document.xml.rels") ? Get(parts, "word/_rels/document.xml.rels") : Doc(E(P, "Relationships"));
        ValidateWordDocument(parts, doc, rels);
        string relsBefore = rels.ToString(SaveOptions.DisableFormatting);
        var adjacentTables = AdjacentTables(body).ToHashSet();
        // Template layout changes rewrite the final section and its header/footer parts,
        // so they keep the narrower subset: one section and simple PAGE fields only.
        if (source is not null && input is not null && (input.marginInches is not null || input.header is not null || input.footer is not null || input.pageNumbers is not null))
        {
            if (body.Descendants(W + "sectPr").Count() > 1) Refuse("Template margin/header/footer/page-number changes are supported only for single-section documents.");
            foreach (var part in parts.Where(p => Regex.IsMatch(p.Key, @"^word/(header|footer)[0-9]+\.xml$")))
            {
                var footer = Xml(part.Value);
                if (footer.Descendants().Any(e => e.Name == W + "fldChar" || e.Name == W + "instrText" || e.Name == W + "fldSimple" && ((string?)e.Attribute(W + "instr"))?.Trim() != "PAGE")) Refuse("Only simple PAGE fields in headers/footers are supported for template header/footer changes.");
            }
        }
        var section = body.Element(W + "sectPr"); if (section is null) { section = E(W, "sectPr"); body.Add(section); }
        var (contentWidth, contentHeight) = ContentArea(body, input?.marginInches);
        Require(contentWidth >= 1440, "At least1inch content width required");
        Require(contentHeight >= 1440, "At least1inch content height required");
        var author = new WordAuthor(policy, parts, rels, contentWidth, contentHeight);
        if (source is not null && input is not null && body.Elements().LastOrDefault(e => e.Name != W + "sectPr") is { } lastBlock)
            new WordEditGuard(body, [lastBlock]).CheckInsertion(lastBlock, false, "end of the template body");
        if (source is null)
        {
            Put(parts, "word/styles.xml", WordStyles(input!.preset));
            AddRel(rels, "styles", "styles.xml"); Content(parts, "word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
        }
        if (input is not null)
        {
            author.StyleIds = MergeWordStyles(parts, rels, input.preset);
            if (input.marginInches is not null || source is null)
            {
                int margin = (int)Math.Round((input.marginInches ?? 1) * 1440);
                section.Elements(W + "pgMar").Remove(); section.Add(E(W, "pgMar", Attr(W, "top", margin), Attr(W, "right", margin), Attr(W, "bottom", margin), Attr(W, "left", margin), Attr(W, "header", 720), Attr(W, "footer", 720), Attr(W, "gutter", 0)));
            }
            if (input.header is not null) SetHeaderFooter(parts, rels, section, true, input.header, false);
            if (input.footer is not null || input.pageNumbers is not null || source is null) SetHeaderFooter(parts, rels, section, false, input.footer, input.pageNumbers ?? source is null);
            foreach (var block in input.blocks) section.AddBeforeSelf(author.Block(block));
        }
        if (edits is not null) ApplyWordEdits(parts, rels, body, edits, author);
        RefuseNewAdjacentTables(body, adjacentTables);
        Require(body.Elements().Count() <= 1001, "Total body blocks max1000");
        PruneWordHyperlinks(doc, rels);
        PutExact(parts, "word/document.xml", doc); if (!parts.ContainsKey("word/_rels/document.xml.rels") || relsBefore != rels.ToString(SaveOptions.DisableFormatting)) PutExact(parts, "word/_rels/document.xml.rels", rels); author.Save(); Save(output, parts);
    }
    static XElement Run(string text)
    {
        WordText(text);
        return E(W, "r", WordMarkup.Lines(text).Select(line => new object?[] { line.Break, E(W, "t", new XAttribute(XNamespace.Xml + "space", "preserve"), line.Text) }));
    }
    static XElement Paragraph(string text, string? style = null) => E(W, "p", style is null ? null : E(W, "pPr", E(W, "pStyle", Attr(W, "val", style))), Run(text));
    static XDocument WordStyles(string preset)
    {
        int size = preset == "compact" ? 20 : 22;
        var normal = E(W, "style", Attr(W, "type", "paragraph"), Attr(W, "default", 1), Attr(W, "styleId", "Normal"), E(W, "name", Attr(W, "val", "Normal")), E(W, "pPr", E(W, "spacing", Attr(W, "after", preset == "compact" ? 60 : 140))), E(W, "rPr", E(W, "rFonts", Attr(W, "ascii", "Calibri"), Attr(W, "hAnsi", "Calibri")), E(W, "sz", Attr(W, "val", size))));
        var root = E(W, "styles", new XAttribute(XNamespace.Xmlns + "w", W), normal);
        foreach (var pair in new[] { ("Title", 40), ("Heading1", 32), ("Heading2", 28), ("Heading3", 26), ("Heading4", 24), ("Heading5", 22), ("Heading6", 22) })
            root.Add(E(W, "style", Attr(W, "type", "paragraph"), Attr(W, "styleId", pair.Item1), E(W, "name", Attr(W, "val", pair.Item1 == "Title" ? "Title" : "heading " + pair.Item1[^1])), E(W, "basedOn", Attr(W, "val", "Normal")), E(W, "next", Attr(W, "val", "Normal")), E(W, "pPr", E(W, "keepNext"), E(W, "spacing", Attr(W, "before", 180), Attr(W, "after", 100)), pair.Item1 == "Title" ? null : E(W, "outlineLvl", Attr(W, "val", int.Parse(pair.Item1[^1..], CultureInfo.InvariantCulture) - 1))), E(W, "rPr", E(W, "b"), E(W, "color", Attr(W, "val", preset == "report" ? "17365D" : "000000")), E(W, "sz", Attr(W, "val", pair.Item2)))));
        return Doc(root);
    }
    static void SetHeaderFooter(Dictionary<string, byte[]> parts, XDocument rels, XElement section, bool header, string? text, bool pages)
    {
        string kind = header ? "header" : "footer";
        var reference = section.Elements(W + (kind + "Reference")).SingleOrDefault(e => (string?)e.Attribute(W + "type") == "default");
        string part;
        if (reference is null)
        {
            int i = 1; while (parts.ContainsKey($"word/{kind}{i}.xml")) i++;
            part = $"word/{kind}{i}.xml";
            string relation = AddRel(rels, kind, part[5..]);
            section.AddFirst(E(W, kind + "Reference", Attr(W, "type", "default"), new XAttribute(R + "id", relation)));
        }
        else
        {
            string id = (string)reference.Attribute(R + "id")!;
            part = ReadingPackage.Resolve("word/document.xml", rels.Root!.Elements().Single(e => (string?)e.Attribute("Id") == id));
        }
        var document = text is null && parts.ContainsKey(part) ? Get(parts, part) : Doc(E(W, header ? "hdr" : "ftr", new XAttribute(XNamespace.Xmlns + "w", W), Paragraph(text ?? "")));
        document.Descendants(W + "fldSimple").Where(e => ((string?)e.Attribute(W + "instr"))?.Trim() == "PAGE").Remove();
        var p = document.Root!.Elements(W + "p").LastOrDefault(); if (p is null) { p = Paragraph(""); document.Root.Add(p); }
        if (pages) { p.Add(Run("  ")); p.Add(E(W, "fldSimple", Attr(W, "instr", " PAGE "), E(W, "r", E(W, "t", "1")))); }
        Put(parts, part, document);
        Content(parts, part, "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml");
    }
    sealed class WordAuthor(FilePolicy policy, Dictionary<string, byte[]> parts, XDocument rels, int availableWidth, int availableHeight)
    {
        XDocument? numbering;
        int? bullets, numbers;
        int imageCount, tableCells, textCharacters;
        // Folira style ids (Title, HeadingN) mapped to the document's own ids for those styles.
        public Dictionary<string, string> StyleIds { get; set; } = [];
        public XElement Block(WordBlock block)
        {
            ArgumentNullException.ThrowIfNull(block); WordText(block.text); textCharacters += block.text?.Length ?? 0; textCharacters += ValidateRuns(block); Require(textCharacters <= 1_000_000, "Word request text max1million characters");
            Require(block.type is "title" or "heading" or "paragraph" or "bullet" or "numbered" or "table" or "image", "Block type must be title, heading, paragraph, bullet, numbered, table or image.");
            if (block.type == "image") return Image(block);
            if (block.type == "table")
            {
                Require(block.rows is { Length: > 0 and <= 1000 } && block.rows[0].Length is > 0 and <= 20 && block.rows.All(r => r.Length == block.rows[0].Length), "Rectangular table max1000rows/20columns");
                tableCells += block.rows!.Sum(r => r.Length); Require(tableCells <= 10000, "Table cells max10000 per call");
                int tableWidth = Math.Min(9000, availableWidth);
                int width = tableWidth / block.rows![0].Length;
                var table = E(W, "tbl", E(W, "tblPr", E(W, "tblW", Attr(W, "w", tableWidth), Attr(W, "type", "dxa")), E(W, "tblBorders", new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => E(W, side, Attr(W, "val", "single"), Attr(W, "sz", 4), Attr(W, "color", "B8C4D0"))))), E(W, "tblGrid", block.rows[0].Select(_ => E(W, "gridCol", Attr(W, "w", width)))));
                for (int r = 0; r < block.rows.Length; r++)
                {
                    var row = E(W, "tr", r == 0 ? E(W, "trPr", E(W, "tblHeader")) : null);
                    foreach (string text in block.rows[r])
                    {
                        WordText(text); textCharacters += text.Length; Require(textCharacters <= 1_000_000, "Word request text bound");
                        var p = Paragraph(text);
                        if (r == 0) p.Descendants(W + "r").First().AddFirst(E(W, "rPr", E(W, "b")));
                        row.Add(E(W, "tc", E(W, "tcPr", E(W, "tcW", Attr(W, "w", width), Attr(W, "type", "dxa")), r == 0 ? E(W, "shd", Attr(W, "fill", "E8EFF7")) : null), p));
                    }
                    table.Add(row);
                }
                return table;
            }
            Require(block.text is not null || block.runs is not null, "Text or runs required for text blocks");
            Require(block.level is >= 1 and <= 6, "Heading/list level1..6");
            string? paragraphStyle = block.type == "title" ? "Title" : block.type == "heading" ? "Heading" + block.level : null;
            if (paragraphStyle is not null) paragraphStyle = StyleIds.GetValueOrDefault(paragraphStyle, paragraphStyle);
            var paragraph = block.runs is null ? Paragraph(block.text!, paragraphStyle) : RunParagraph(block.runs, paragraphStyle, rels);
            if (block.type == "heading") paragraph.Element(W + "pPr")!.Add(E(W, "outlineLvl", Attr(W, "val", block.level - 1)));
            if (block.type is "bullet" or "numbered")
            {
                int id = Numbering(block.type == "bullet");
                paragraph.AddFirst(E(W, "pPr", E(W, "numPr", E(W, "ilvl", Attr(W, "val", block.level - 1)), E(W, "numId", Attr(W, "val", id)))));
            }
            return paragraph;
        }
        int Numbering(bool bullet)
        {
            int? existing = bullet ? bullets : numbers; if (existing is not null) return existing.Value;
            numbering ??= parts.ContainsKey("word/numbering.xml") ? Get(parts, "word/numbering.xml") : Doc(E(W, "numbering", new XAttribute(XNamespace.Xmlns + "w", W)));
            int abstractId = numbering.Root!.Elements(W + "abstractNum").Select(e => (int)e.Attribute(W + "abstractNumId")!).DefaultIfEmpty(-1).Max() + 1;
            int numId = numbering.Root.Elements(W + "num").Select(e => (int)e.Attribute(W + "numId")!).DefaultIfEmpty(0).Max() + 1;
            var definition = E(W, "abstractNum", Attr(W, "abstractNumId", abstractId), E(W, "multiLevelType", Attr(W, "val", "multilevel")));
            for (int level = 0; level < 6; level++)
                definition.Add(E(W, "lvl", Attr(W, "ilvl", level), E(W, "start", Attr(W, "val", 1)), E(W, "numFmt", Attr(W, "val", bullet ? "bullet" : "decimal")), E(W, "lvlText", Attr(W, "val", bullet ? "\u2022" : "%" + (level + 1) + ".")), E(W, "lvlJc", Attr(W, "val", "left")), E(W, "pPr", E(W, "ind", Attr(W, "left", (level + 1) * 720), Attr(W, "hanging", 360)))));
            // CT_Numbering order: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup? (Word writes the last one).
            InsertInOrder(numbering.Root, definition, "num", "numIdMacAtCleanup");
            InsertInOrder(numbering.Root, E(W, "num", Attr(W, "numId", numId), E(W, "abstractNumId", Attr(W, "val", abstractId))), "numIdMacAtCleanup");
            if (bullet) bullets = numId; else numbers = numId;
            AddRel(rels, "numbering", "numbering.xml"); Content(parts, "word/numbering.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"); return numId;
        }
        XElement Image(WordBlock block)
        {
            Require(++imageCount <= 16 && block.imagePath is not null && block.expectedImageRevision is not null && block.widthInches is >= .1 and <= 10 && block.heightInches is >= .1 and <= 10, "Image path/revision and dimensions .1..10inches; max16images");
            Require(block.widthInches * 1440 <= availableWidth && block.heightInches * 1440 <= availableHeight, "Image exceeds section content area");
            string path = policy.Authorize(block.imagePath!);
            using var lease = new SourceLease(path, block.expectedImageRevision, policy, SourceUse.Process);
            Require(lease.Stream.Length <= 8_000_000, "Image max8MB");
            using var memory = new MemoryStream(); lease.Stream.CopyTo(memory); byte[] bytes = memory.ToArray(); lease.Verify();
            bool png = bytes.Length > 8 && bytes.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 });
            bool jpeg = bytes.Length > 3 && bytes[0] == 255 && bytes[1] == 216 && bytes[2] == 255;
            Require(png || jpeg, "Embedded image must have PNG/JPEG signature");
            int i = 1; string extension = png ? "png" : "jpg"; while (parts.ContainsKey($"word/media/folira{i}.{extension}")) i++;
            string part = $"word/media/folira{i}.{extension}"; parts.Add(part, bytes); Content(parts, part, png ? "image/png" : "image/jpeg");
            string id = AddRel(rels, "image", part[5..]);
            int docId = parts.Where(p => p.Key == "word/document.xml").SelectMany(p => Xml(p.Value).Descendants(WP + "docPr")).Select(e => (int?)e.Attribute("id") ?? 0).DefaultIfEmpty().Max() + imageCount;
            long cx = (long)(block.widthInches * 914400), cy = (long)(block.heightInches * 914400);
            var picture = E(PIC, "pic", E(PIC, "nvPicPr", E(PIC, "cNvPr", new XAttribute("id", 0), new XAttribute("name", "Embedded image")), E(PIC, "cNvPicPr")), E(PIC, "blipFill", E(A, "blip", new XAttribute(R + "embed", id)), E(A, "stretch", E(A, "fillRect"))), E(PIC, "spPr", E(A, "xfrm", E(A, "off", new XAttribute("x", 0), new XAttribute("y", 0)), E(A, "ext", new XAttribute("cx", cx), new XAttribute("cy", cy))), E(A, "prstGeom", new XAttribute("prst", "rect"), E(A, "avLst"))));
            var inline = E(WP, "inline", new XAttribute("distT", 0), new XAttribute("distB", 0), new XAttribute("distL", 0), new XAttribute("distR", 0), E(WP, "extent", new XAttribute("cx", cx), new XAttribute("cy", cy)), E(WP, "docPr", new XAttribute("id", docId), new XAttribute("name", "Folira image " + docId)), E(WP, "cNvGraphicFramePr", E(A, "graphicFrameLocks", new XAttribute("noChangeAspect", 1))), E(A, "graphic", E(A, "graphicData", new XAttribute("uri", PIC.NamespaceName), picture)));
            return E(W, "p", E(W, "r", E(W, "drawing", inline)));
        }
        public void Save() { if (numbering is not null) Put(parts, "word/numbering.xml", numbering); }
    }
}






