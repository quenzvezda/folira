using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WorkbookReader
{
    public IEnumerable<object> Inspect(CancellationToken ct)
    {
        if (delimited is not null)
        {
            yield return delimited.Inspect();
            yield break;
        }
        foreach (var unsupported in UnsupportedSheets)
            yield return unsupported;
        foreach (var sheet in Sheets)
        {
            int minC = 16385, minR = 1048577, maxC = 0, maxR = 0, count = 0, pictures = 0;
            foreach (var row in Rows(sheet.Name, ct))
                foreach (var cell in row.Cells)
                {
                    var p = Address(cell.Address);
                    minC = Math.Min(minC, p.Col);
                    maxC = Math.Max(maxC, p.Col);
                    minR = Math.Min(minR, p.Row);
                    maxR = Math.Max(maxR, p.Row);
                    count++;
                    if (cell.Image is not null) pictures++;
                }
            using var r = Reader(zip.GetEntry(sheet.Part)!.Open());
            string? declared = null;
            var structures = new HashSet<string>();
            while (r.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (r.NodeType != XmlNodeType.Element)
                    continue;
                if (r.LocalName == "dimension")
                    declared = r.GetAttribute("ref");
                if (r.LocalName is "drawing" or "legacyDrawing" or "mergeCells" or "tableParts" or "extLst" or "oleObjects" or "conditionalFormatting")
                    structures.Add(r.LocalName);
            }
            // storedCellArea is the bounding box of stored cells (styled blanks included), not
            // Excel's UsedRange; docs/TOOLS.md explains it. Empty or default facts are omitted.
            var item = new Dictionary<string, object?>
            {
                ["sheet"] = sheet.Name,
                ["state"] = sheet.State,
                ["locator"] = sheet.Part,
                ["storedCellArea"] = count == 0 ? null : $"{Column(minC)}{minR}:{Column(maxC)}{maxR}",
                ["storedCellCount"] = count
            };
            if (declared is not null) item["declaredDimension"] = declared;
            if (Date1904) item["dateSystem"] = "1904";
            if (hiddenRows.TryGetValue(sheet.Name, out var hidden)) item["hiddenRows"] = hidden.Count;
            if (pictures > 0) item["imageCells"] = pictures;
            if (structures.Contains("drawing") && FloatingImages(sheet).Count is > 0 and var floating) item["floatingImages"] = floating;
            if (structures.Count > 0) item["presentStructuresOutsideCellValueScope"] = structures.Order().ToArray();
            yield return item;
        }
    }
    public IEnumerable<object> Find(string[] sheets, string keyHeader, string key, string[] columns, int? headerRow, CancellationToken ct, string keyType = "stored", string format = "compact", int? maxTextChars = null)
    {
        if (columns is { Length: 0 }) throw new InputException(EmptyColumns);
        if (sheets is null || columns is null || key is null || sheets.Length is < 1 or > 16 || sheets.Any(s => string.IsNullOrWhiteSpace(s) || s.Length > 128) || columns.Length > 32 || string.IsNullOrWhiteSpace(keyHeader) || keyHeader.Length > 128 || key.Length > 64000 || columns.Any(c => string.IsNullOrWhiteSpace(c) || c.Length > 128))
            throw new InputException("Lookup bounds: sheets 1..16 names, keyHeader 1..128 characters, key up to 64000 characters, columns 1..32 names of 1..128 characters.");
        if (keyType is not ("stored" or "date")) throw new InputException("keyType must be stored or date.");
        if (format is not ("compact" or "detailed" or "table")) throw new InputException("format must be table, compact or detailed.");
        DateOnly dateKey = default;
        if (keyType == "date" && (key.Length != 10 || !DateOnly.TryParseExact(key, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out dateKey)))
            throw new InputException("With keyType date, key must be a real calendar date written yyyy-MM-dd.");
        bool Matches(StoredCell cell) => keyType == "stored" ? cell.Value == key : LookupCalendarDate(cell) == dateKey;
        foreach (string sheet in sheets)
        {
            var needed = new[] { keyHeader }.Concat(columns).Distinct(StringComparer.Ordinal).ToArray();
            if (headerRow is < 1 or > 1048576)
                throw new InputException("headerRow must be 1..1048576; omit it to detect the header in rows 1..50.");
            var candidates = new List<(int Row, Dictionary<string, List<int>> Map)>();
            var scannedRows = new List<(int, List<StoredCell>)>();
            foreach (var row in Rows(sheet, ct, headerRow ?? 1, headerRow ?? 50))
            {
                if (headerRow.HasValue && row.Row != headerRow)
                    continue;
                scannedRows.Add(row);
                var map = row.Cells.Where(c => c.Value is not null).GroupBy(c => c.Value!, StringComparer.Ordinal).ToDictionary(g => g.Key, g => g.Select(c => Address(c.Address).Col).ToList(), StringComparer.Ordinal);
                if (needed.All(map.ContainsKey))
                    candidates.Add((row.Row, map));
            }
            if (candidates.Count == 0)
            {
                yield return HeaderNotFound(sheet, needed, scannedRows);
                continue;
            }
            if (candidates.Count != 1 || candidates[0].Map.Where(x => needed.Contains(x.Key)).Any(x => x.Value.Count != 1))
            {
                yield return new
                {
                    sheet,
                    status = "ambiguous_header",
                    candidateRows = candidates.Select(x => x.Row).ToArray(),
                    duplicateHeaders = candidates.SelectMany(x => x.Map.Where(h => needed.Contains(h.Key) && h.Value.Count > 1).Select(h => new { row = x.Row, header = h.Key, columnIndices = h.Value })).ToArray(),
                    matching = "exact ordinal, no trimming; detected headers scan rows 1..50"
                };
                continue;
            }
            var found = candidates[0];
            // First scan establishes complete match count. Second scan streams matches without
            // retaining every selected cell in memory. A page never implies key uniqueness early.
            int matches = 0;
            foreach (var row in Rows(sheet, ct, found.Row + 1, selectedColumns: new HashSet<int> { found.Map[keyHeader][0] }))
            {
                if (row.Cells.Any(c => Address(c.Address).Col == found.Map[keyHeader][0] && Matches(c)))
                    matches++;
            }
            yield return LookupResult(sheet, matches > 1 ? "multiple_rows" : matches == 1 ? "unique_key" : "key_not_found", found.Row, matches, key);
            foreach (var row in Rows(sheet, ct, found.Row + 1, selectedColumns: needed.Select(h => found.Map[h][0]).ToHashSet()))
            {
                if (!row.Cells.Any(c => Address(c.Address).Col == found.Map[keyHeader][0] && Matches(c)))
                    continue;
                yield return LookupRow(sheet, row.Row, row.Cells, columns.Distinct(StringComparer.Ordinal).Select(header => (header, found.Map[header][0])), format, maxTextChars: maxTextChars);
            }
        }
    }
    static readonly string[] lookupDateFormats = ["yyyy-MM-dd", "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF"];
    static DateOnly? LookupCalendarDate(StoredCell cell)
    {
        string? value;
        if (cell.ValueType == "number" &&
            (cell.InterpretationStatus?.StartsWith("date_serial_1900;", StringComparison.Ordinal) == true || cell.InterpretationStatus?.StartsWith("date_serial_1904;", StringComparison.Ordinal) == true))
            value = cell.Interpretation;
        else if (cell.ValueType == "iso-date")
            value = cell.Value;
        else return null;
        // Conservative ISO subset: date or local date-time including seconds, at most
        // seven fractional digits. A Z/offset is deliberately not converted or ignored.
        if (value is null || !Regex.IsMatch(value, @"^[0-9]{4}-[0-9]{2}-[0-9]{2}(?:T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]{1,7})?)?$", RegexOptions.CultureInvariant) ||
            !DateTime.TryParseExact(value, lookupDateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date))
            return null;
        return DateOnly.FromDateTime(date);
    }
    public IEnumerable<object> Comments(string sheet, CancellationToken ct)
    {
        var info = Sheet(sheet);
        var relationships = Relationships(zip, info.Part);
        var threads = ReadThreadedComments(sheet, info.Part, relationships, ct);
        foreach (var rel in relationships)
        {
            ct.ThrowIfCancellationRequested();
            string type = (string?)rel.Attribute("Type") ?? "";
            if (IsThreadedRelationship(type))
            {
                foreach (var item in threads.Items(rel))
                    yield return item;
                continue;
            }
            if (!type.EndsWith("/comments", StringComparison.Ordinal))
                continue;
            var part = Resolve(info.Part, rel);
            var doc = Load(zip, part);
            var authors = doc.Descendants(S + "author").Select(a => a.Value).ToArray();
            foreach (var comment in doc.Descendants(S + "comment"))
            {
                string address = (string?)comment.Attribute("ref") ?? throw new InvalidDataException("Note cell missing");
                Address(address);
                int author = (int?)comment.Attribute("authorId") ?? -1;
                string? authorName = author >= 0 && author < authors.Length ? authors[author] : null;
                if (threads.IsPlaceholder(comment, authorName, address))
                    continue;
                string text = Text(comment.Descendants(S + "t"));
                TextBound(text);
                yield return new
                {
                    sheet,
                    address,
                    locator = part + "#" + address,
                    type = "legacy_note",
                    supported = true,
                    author = authorName,
                    text
                };
            }
        }
    }
    static object ValueSignature(StoredCell c)
    {
        // Equal pictures have equal contents, whatever their part is called in each file.
        if (c.Image is not null)
            return new
            {
                type = "image",
                value = c.Image.Bytes + ":" + c.Image.Checksum
            };
        if (c.Interpretation is not null)
        {
            string kind = c.InterpretationStatus?.StartsWith("date_serial_", StringComparison.Ordinal) == true ? "date" : c.InterpretationStatus?.Split(';')[0] ?? "interpreted";
            return new
            {
                type = kind,
                value = c.Interpretation
            };
        }
        if (c.ValueType == "number" && decimal.TryParse(c.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out decimal value))
            return new
            {
                type = "number",
                value = value.ToString("G29", System.Globalization.CultureInfo.InvariantCulture)
            };
        return new
        {
            type = c.ValueType,
            value = c.Value
        };
    }
    public static IEnumerable<object> Compare(WorkbookReader left, RangeSelection a, WorkbookReader right, RangeSelection b, string mode, CancellationToken ct)
    {
        if (mode is not ("value" or "raw" or "formula"))
            throw new InputException("mode must be value, raw or formula.");
        var x = left.Rectangle(a.Range);
        var y = right.Rectangle(b.Range);
        if (x.C2 - x.C1 != y.C2 - y.C1 || x.R2 - x.R1 != y.R2 - y.R1)
            throw new InputException("Both compared ranges must have the same number of rows and columns.");
        a = left.WithSheets([a])[0];
        b = right.WithSheets([b])[0];
        var lc = left.Selected(a.Sheet!, a.Range, ct);
        var rc = right.Selected(b.Sheet!, b.Range, ct);
        for (int r = 0; r <= x.R2 - x.R1; r++)
            for (int c = 0; c <= x.C2 - x.C1; c++)
            {
                string la = Column(x.C1 + c) + (x.R1 + r), ra = Column(y.C1 + c) + (y.R1 + r);
                var l = lc.GetValueOrDefault(la) ?? Blank(la);
                var rr = rc.GetValueOrDefault(ra) ?? Blank(ra);
                object Signature(StoredCell cell) => mode switch
                {
                    "formula" => FormulaSignature(cell),
                    "raw" => new { cell.RawValue, cell.ValueType, cell.NumberFormat },
                    _ => ValueSignature(cell)
                };
                bool different = JsonSerializer.Serialize(Signature(l)) != JsonSerializer.Serialize(Signature(rr));
                if (different && mode == "formula")
                    yield return FormulaDifference(left, a, la, l, right, b, ra, rr);
                else if (different)
                    yield return new
                    {
                        left = new
                        {
                            sheet = a.Sheet,
                            address = la,
                            locator = left.Sheet(a.Sheet!).Part + "#" + la,
                            cell = l
                        },
                        right = new
                        {
                            sheet = b.Sheet,
                            address = ra,
                            locator = right.Sheet(b.Sheet!).Part + "#" + ra,
                            cell = rr
                        },
                        mode
                    };
            }
    }
}
