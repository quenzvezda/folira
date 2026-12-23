using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Folira;

// Preservation policy for targeted workbook edits (edit_workbook, template-seeded
// create_workbook, append_rows, replace_values). A cell edit rewrites only the targeted
// <c> elements and the parts it must extend (styles, shared-string count, calcChain), so
// every other part is carried byte-for-byte and every other node of a rewritten part is
// carried unchanged. Inert content therefore only has to be preserved, not understood.
// Refused are active or external content and constructs that a cell edit could corrupt
// or silently invalidate; the cell-level refusals are in RefuseUnsafeTargets.
public static partial class PackageWriter
{
    const int MaxEditParts = 256;

    // Last segment of a relationship type URI.
    static readonly HashSet<string> refusedRelationships = new(StringComparer.OrdinalIgnoreCase)
    {
        "vbaProject", "vbaProjectSignature", "xlMacrosheet", "xlIntlMacrosheet", "dialogsheet",
        "connections", "queryTable", "xmlMaps", "tableSingleCells",
        "volatileDependencies", "oleObject", "package", "control", "activeXControlBinary", "ctrlProp",
        "attachedToolbars", "keyMapCustomizations", "origin", "signature", "certificate"
    };

    static readonly string[] refusedContentTypes =
    [
        "macroEnabled", "vbaProject", "ms-office.vba", "macrosheet", "dialogsheet", "connections",
        "queryTable", "xmlMaps", "tableSingleCells", "volatileDependencies", "oleObject", "activeX",
        "controlproperties", "digital-signature"
    ];

    static readonly Regex refusedPart = new(
        @"^(xl/(macrosheets|dialogsheets|queryTables|activeX|embeddings|ctrlProps)/|xl/(connections|xmlMaps|volatileDependencies)\.xml$|_xmlsignatures/)|vbaProject",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    static void RefuseActive(string found) => Refuse(
        "Macros, DDE/OLE links, data connections/query tables, XML maps, real-time data, embedded/OLE objects, " +
        "ActiveX/form controls and digital signatures are outside targeted editing (found " + found + ").");

    static string RelationshipKind(XElement relationship) => ((string?)relationship.Attribute("Type") ?? "").Split('/').Last();

    // Workbook counterpart of Package(): a deny-list for content that is never carried and
    // the same structural checks (bounds, relationships resolve, content types cover parts).
    static Dictionary<string, byte[]> WorkbookPackage(string? source)
    {
        if (source is null)
            return [];
        using var zip = ReadingPackage.Open(source);
        if (zip.Entries.Count > MaxEditParts)
            Refuse("Editing is limited to packages of at most " + MaxEditParts + " parts.");
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long aggregate = 0;
        foreach (var entry in zip.Entries)
        {
            if (entry.Length > 16_000_000 || (aggregate += entry.Length) > 64_000_000)
                Refuse("Editing is limited to 64 MB expanded packages and 16 MB per part.");
            string name = entry.FullName;
            if (name.EndsWith('/'))
                continue;
            if (refusedPart.IsMatch(name))
                RefuseActive(name);
            using var input = entry.Open();
            using var output = new MemoryStream();
            input.CopyTo(output);
            result.Add(name, output.ToArray());
            // A link to another workbook is inert here: its part, target and last values are carried
            // byte for byte, and nothing follows it.
            if (name.StartsWith(WorkbookLinks.Folder, StringComparison.OrdinalIgnoreCase) && !name.StartsWith(WorkbookLinks.RelationshipFolder, StringComparison.OrdinalIgnoreCase)
                && (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) || !WorkbookLinks.IsWorkbookLink(Xml(result[name]).Root)))
                RefuseActive(name);
        }
        foreach (var (name, bytes) in result.Where(p => p.Key.EndsWith(".rels", StringComparison.Ordinal)))
        {
            var xml = Xml(bytes);
            if (xml.Root?.Name != P + "Relationships")
                Refuse("Unsupported relationships namespace.");
            foreach (var relationship in xml.Root!.Elements())
            {
                if (relationship.Name != P + "Relationship")
                    Refuse("Unknown relationship element.");
                string kind = RelationshipKind(relationship);
                if (refusedRelationships.Contains(kind))
                    RefuseActive("relationship type " + kind + " in " + name);
                if ((string?)relationship.Attribute("TargetMode") == "External")
                {
                    // Hyperlink targets are never resolved or fetched; Excel follows them only
                    // when a user clicks. Other external targets (linked images, OLE) are refused.
                    if (!kind.Equals("hyperlink", StringComparison.OrdinalIgnoreCase) && !WorkbookLinks.IsPath(name, relationship))
                        Refuse("External relationships other than hyperlinks and links to workbooks are outside targeted editing (found " + kind + " in " + name + ").");
                    continue;
                }
                string owner = name == "_rels/.rels" ? "" : name.Replace("/_rels/", "/")[..^5];
                if (!result.ContainsKey(ReadingPackage.Resolve(owner, relationship)))
                    Refuse("Relationship refers to an absent part.");
            }
        }
        var types = Get(result, "[Content_Types].xml");
        if (types.Root?.Name != C + "Types")
            Refuse("Unsupported content-types namespace.");
        const string main = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        if (types.Root!.Elements(C + "Override").Count(t => (string?)t.Attribute("PartName") == "/xl/workbook.xml" && (string?)t.Attribute("ContentType") == main) != 1)
            Refuse("Missing or unsupported main content type.");
        var root = Get(result, "_rels/.rels").Root!;
        if (root.Elements().Count(r => (string?)r.Attribute("Type") == Relationship + "officeDocument" && ReadingPackage.Resolve("", r) == "xl/workbook.xml") != 1)
            Refuse("Missing or ambiguous main document relationship.");
        foreach (var type in types.Root.Elements())
        {
            if (type.Name != C + "Default" && type.Name != C + "Override")
                Refuse("Unknown content-types element.");
            string contentType = (string?)type.Attribute("ContentType") ?? "";
            if (refusedContentTypes.Any(t => contentType.Contains(t, StringComparison.OrdinalIgnoreCase)))
                RefuseActive("content type " + contentType);
            if (type.Name == C + "Override" && !result.ContainsKey(((string?)type.Attribute("PartName") ?? "").TrimStart('/')))
                Refuse("Content type references an absent part.");
        }
        return result;
    }

    static IEnumerable<string> WorksheetParts(Dictionary<string, byte[]> parts)
    {
        if (!parts.ContainsKey("[Content_Types].xml"))
            return [];
        const string worksheet = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
        return Get(parts, "[Content_Types].xml").Root!.Elements(C + "Override")
            .Where(t => (string?)t.Attribute("ContentType") == worksheet)
            .Select(t => ((string)t.Attribute("PartName")!).TrimStart('/'))
            .Where(parts.ContainsKey)
            .Concat(parts.Keys.Where(n => Regex.IsMatch(n, @"^xl/worksheets/sheet[0-9]+\.xml$")))
            .Distinct(StringComparer.Ordinal)
            .ToArray();
    }

    // Workbook-level protection is never bypassed: structure protection guards sheet
    // creation, and a write-reservation password guards saving the file.
    static void ValidateWorkbookForEdit(XDocument workbook)
    {
        if (workbook.Root?.Name != S + "workbook")
            Refuse("Workbook root is outside the transitional SpreadsheetML namespace.");
        if (workbook.Root!.Elements(S + "workbookProtection").Any() || workbook.Root.Elements(S + "fileSharing").Any())
            Refuse("Workbook structure protection or a write-reservation password is present; targeted editing never removes or bypasses protection.");
    }

    static void ValidateWorksheetForEdit(XDocument sheet)
    {
        if (sheet.Root?.Name != S + "worksheet")
            Refuse("Worksheet root is outside the transitional SpreadsheetML namespace.");
        if (sheet.Descendants(S + "oleObjects").Any() || sheet.Descendants(S + "controls").Any())
            RefuseActive("embedded objects or controls on a worksheet");
        SharedFormulaEditing.ValidateForEdit(sheet);
    }

    static bool HasValue(CellInput cell) => cell.clear || cell.text is not null || cell.number is not null || cell.boolean is not null || cell.formula is not null;

    static (int C1, int R1, int C2, int R2)? Area(string? reference)
        => SharedFormulaTranslator.TryRange(reference, out var range) ? range : null;

    static IEnumerable<XElement> SheetRelationships(Dictionary<string, byte[]> parts, string part, string kind)
        => parts.ContainsKey(ReadingPackage.Rels(part))
            ? Get(parts, ReadingPackage.Rels(part)).Root!.Elements(P + "Relationship")
                .Where(r => (string?)r.Attribute("TargetMode") != "External" && RelationshipKind(r).Equals(kind, StringComparison.OrdinalIgnoreCase))
            : [];

    // Cell-level refusals for one requested sheet, checked before anything is changed.
    static void RefuseUnsafeTargets(Dictionary<string, byte[]> parts, string part, XDocument sheet, IReadOnlyList<CellInput> cells)
    {
        if (sheet.Descendants(S + "sheetProtection").Any())
            Refuse("Worksheet editing protection is present; targeted editing never removes or bypasses protection.");
        if (sheet.Descendants(S + "row").Any(r => r.Attribute("r") is null) || sheet.Descendants(S + "c").Any(c => c.Attribute("r") is null))
            Refuse("Rows or cells without explicit addresses are outside targeted editing.");
        var targets = cells.Select(c => (Cell: c, Position: ReadingPackage.Address(c.address))).ToArray();
        foreach (var relation in SheetRelationships(parts, part, "table"))
        {
            var table = Get(parts, ReadingPackage.Resolve(part, relation)).Root!;
            var area = Area((string?)table.Attribute("ref"));
            if (table.Name != S + "table" || area is null)
                Refuse("Table part is outside the supported SpreadsheetML subset.");
            var range = area!.Value;
            int header = (int?)table.Attribute("headerRowCount") ?? 1, totals = (int?)table.Attribute("totalsRowCount") ?? 0;
            foreach (var (cell, at) in targets.Where(t => HasValue(t.Cell) && SharedFormulaTranslator.Contains(range, t.Position)))
            {
                if (header > 0 && at.Row == range.R1)
                    Refuse("Table header content edits require coordinated column renaming and are currently refused; header style edits are supported");
                if (totals > 0 && at.Row > range.R2 - totals)
                    Refuse("Cell " + cell.address + " is in a table totals row, whose labels and functions live in the table definition; totals-row content edits are refused.");
            }
        }
        foreach (var relation in SheetRelationships(parts, part, "pivotTable"))
        {
            var location = Get(parts, ReadingPackage.Resolve(part, relation)).Root?.Element(S + "location");
            var area = Area((string?)location?.Attribute("ref"));
            if (area is null)
                Refuse("PivotTable location is outside the supported subset.");
            var body = area!.Value;
            // Report filters (page fields) sit above the body with one spacer row.
            int pages = (int?)location!.Attribute("rowPageCount") ?? 0, pageColumns = (int?)location.Attribute("colPageCount") ?? 0;
            var output = pages > 0
                ? (body.C1, Math.Max(1, body.R1 - pages - 1), Math.Max(body.C2, body.C1 + 2 * Math.Max(1, pageColumns) - 1), body.R2)
                : body;
            foreach (var target in targets.Where(t => SharedFormulaTranslator.Contains(output, t.Position)))
                Refuse("Cell " + target.Cell.address + " is inside a PivotTable output range, which Excel regenerates from its cache; editing it is refused.");
        }
        var merged = sheet.Root!.Element(S + "mergeCells")?.Elements(S + "mergeCell").Select(m => Area((string?)m.Attribute("ref"))).OfType<(int C1, int R1, int C2, int R2)>().ToArray() ?? [];
        foreach (var (cell, at) in targets.Where(t => HasValue(t.Cell)))
            if (merged.Any(m => SharedFormulaTranslator.Contains(m, at) && (m.C1, m.R1) != at))
                Refuse("Cell " + cell.address + " is hidden inside a merged area; write to its top-left cell instead.");
        var addresses = targets.Select(t => t.Cell.address).ToHashSet(StringComparer.Ordinal);
        foreach (var existing in sheet.Descendants(S + "c").Where(c => addresses.Contains((string?)c.Attribute("r") ?? "")))
            if (existing.Attribute("cm") is not null || existing.Attribute("vm") is not null)
                Refuse("Cell " + (string?)existing.Attribute("r") + " carries cell/value metadata (dynamic array, rich value or data type) that a targeted edit cannot rewrite safely.");
    }

    // A missing cell displays its row's format (customFormat) or else its column's; a new <c>
    // without s would be General, so it takes that style explicitly.
    static string? InheritedStyle(XElement worksheet, XElement? row, int column)
    {
        if (row?.Attribute("s") is { } rowStyle && (string?)row.Attribute("customFormat") is "1" or "true")
            return rowStyle.Value;
        string? style = (string?)worksheet.Element(S + "cols")?.Elements(S + "col").FirstOrDefault(c => (int?)c.Attribute("min") <= column && (int?)c.Attribute("max") >= column)?.Attribute("style");
        return style is null or "0" ? null : style;
    }

    // A row's spans attribute is an optimization hint; widen it rather than leave it wrong.
    static void WidenSpans(XElement row, int column)
    {
        var spans = (string?)row.Attribute("spans");
        if (spans is null)
            return;
        var match = Regex.Match(spans, @"^([0-9]+):([0-9]+)$");
        if (!match.Success)
        {
            row.Attribute("spans")!.Remove();
            return;
        }
        int low = int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        int high = int.Parse(match.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (column < low || column > high)
            row.SetAttributeValue("spans", Math.Min(low, column) + ":" + Math.Max(high, column));
    }

    // Keeps a declared dimension when it still covers every stored cell, otherwise widens it.
    static void UpdateDimension(XDocument sheet, IEnumerable<string> written)
    {
        var dimension = sheet.Root!.Element(S + "dimension");
        if (dimension is null)
            return;
        var positions = written.Select(ReadingPackage.Address).ToArray();
        if (positions.Length == 0)
            return;
        var declared = Area((string?)dimension.Attribute("ref"));
        int c1 = positions.Min(p => p.Col), r1 = positions.Min(p => p.Row), c2 = positions.Max(p => p.Col), r2 = positions.Max(p => p.Row);
        if (declared is { } d)
        {
            if (positions.All(p => SharedFormulaTranslator.Contains(d, p)))
                return;
            (c1, r1, c2, r2) = (Math.Min(c1, d.C1), Math.Min(r1, d.R1), Math.Max(c2, d.C2), Math.Max(r2, d.R2));
        }
        else
        {
            // An unparsable or empty declaration: widen to every stored cell.
            foreach (var p in sheet.Descendants(S + "c").Select(c => (string?)c.Attribute("r")).OfType<string>().Select(ReadingPackage.Address))
                (c1, r1, c2, r2) = (Math.Min(c1, p.Col), Math.Min(r1, p.Row), Math.Max(c2, p.Col), Math.Max(r2, p.Row));
        }
        string reference = ReadingPackage.Column(c1) + r1 + (c1 == c2 && r1 == r2 ? "" : ":" + ReadingPackage.Column(c2) + r2);
        dimension.SetAttributeValue("ref", reference);
    }

    // Worksheets and shared strings can be large; keep them unindented as Excel writes them.
    static void PutCompact(Dictionary<string, byte[]> parts, string name, XDocument xml)
    {
        using var stream = new MemoryStream();
        xml.Save(stream, SaveOptions.DisableFormatting);
        parts[name] = stream.ToArray();
    }

    static int SharedStringReferences(XDocument sheet) => sheet.Descendants(S + "c").Count(c => (string?)c.Attribute("t") == "s");

    static int SharedStringReferences(byte[] sheet)
    {
        using var stream = new MemoryStream(sheet);
        using var reader = ReadingPackage.Reader(stream);
        int count = 0;
        while (reader.Read())
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c" && reader.NamespaceURI == S.NamespaceName && reader.GetAttribute("t") == "s")
                count++;
        return count;
    }

    // Written text is stored inline (t="inlineStr"), so shared-string indexes never move and
    // uniqueCount is unchanged. The table's optional total-reference count is adjusted by the
    // references the edit removed, so an accurate count stays accurate.
    static void AdjustSharedStringCount(Dictionary<string, byte[]> parts, XDocument rels, int delta)
    {
        if (delta == 0)
            return;
        var relation = rels.Root!.Elements().FirstOrDefault(r => RelationshipKind(r) == "sharedStrings" && (string?)r.Attribute("TargetMode") != "External");
        if (relation is null)
            return;
        string part = ReadingPackage.Resolve("xl/workbook.xml", relation);
        if (!parts.ContainsKey(part))
            return;
        var table = Get(parts, part);
        if (table.Root?.Name != S + "sst" || !int.TryParse((string?)table.Root.Attribute("count"), out int count))
            return;
        table.Root.SetAttributeValue("count", Math.Max(0, count + delta));
        PutCompact(parts, part, table);
    }

    static void RemoveCalculationChain(Dictionary<string, byte[]> parts, XDocument rels)
    {
        parts.Remove("xl/calcChain.xml");
        rels.Root!.Elements().Where(r => ((string?)r.Attribute("Type"))?.EndsWith("/calcChain", StringComparison.Ordinal) == true).Remove();
        var types = Get(parts, "[Content_Types].xml");
        types.Root!.Elements().Where(e => (string?)e.Attribute("PartName") == "/xl/calcChain.xml").Remove();
        Put(parts, "[Content_Types].xml", types);
    }

    // XDocument serialization differs lexically from Excel's; a part whose node tree did not
    // change keeps its original bytes.
    static void RestoreUnchangedParts(Dictionary<string, byte[]> original, Dictionary<string, byte[]> parts)
    {
        foreach (string name in parts.Keys.ToArray())
        {
            if (!original.TryGetValue(name, out var before) || ReferenceEquals(before, parts[name]) || before.AsSpan().SequenceEqual(parts[name]))
                continue;
            if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) && !name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                continue;
            if (SameNodes(Xml(before), Xml(parts[name])))
                parts[name] = before;
        }
    }

    // Node equality ignoring namespace declarations and indentation: serialization drops
    // redundant redeclarations (Excel repeats xmlns:mc and xmlns:x15 on nested elements) and
    // indents element-only content. Whitespace-only text beside child elements is formatting.
    internal static bool SameNodes(XDocument a, XDocument b)
    {
        static XElement Strip(XElement element)
        {
            var copy = new XElement(element);
            foreach (var e in copy.DescendantsAndSelf())
                e.Attributes().Where(x => x.IsNamespaceDeclaration).Remove();
            copy.DescendantNodes().OfType<XText>().Where(t => string.IsNullOrWhiteSpace(t.Value) && t.Parent!.HasElements).ToArray().Remove();
            return copy;
        }
        return a.Root is not null && b.Root is not null && XNode.DeepEquals(Strip(a.Root), Strip(b.Root));
    }

    // Disclosures for carried content whose meaning depends on cell values.
    static List<string> CarriedContentNotes(Dictionary<string, byte[]> parts, bool calculationChainRemoved, bool inlineText, bool validationsOnEditedSheets)
    {
        var notes = new List<string>();
        if (parts.Keys.Any(n => n.StartsWith(WorkbookLinks.Folder, StringComparison.OrdinalIgnoreCase)))
            notes.Add("Links to other workbooks are carried unchanged and were not refreshed; a relative link is resolved from the folder of the new file.");
        if (parts.Keys.Any(n => n.StartsWith("xl/pivotCache/", StringComparison.OrdinalIgnoreCase)))
            notes.Add("PivotTable caches are carried unchanged and are not refreshed; PivotTables show their previous data until refreshed in Excel.");
        if (parts.Keys.Any(n => n.StartsWith("xl/charts/", StringComparison.OrdinalIgnoreCase)))
            notes.Add("Charts are carried unchanged; Excel redraws them from the edited cells when it opens the workbook.");
        if (validationsOnEditedSheets)
            notes.Add("Data validation rules are carried unchanged and are not evaluated against written values.");
        if (calculationChainRemoved)
            notes.Add("Formulas were added or removed, so the calculation chain (xl/calcChain.xml) was removed; Excel rebuilds it.");
        if (inlineText)
            notes.Add("Written text is stored as inline strings; existing shared strings keep their indexes and Excel converts inline strings when it next saves.");
        return notes;
    }
}
