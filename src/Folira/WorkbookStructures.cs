using System.Xml;
using System.Xml.Linq;
using static Folira.ReadingPackage;

namespace Folira;

public sealed partial class WorkbookReader
{
    const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    const string XM = "http://schemas.microsoft.com/office/excel/2006/main";
    const int MaxStructureText = 2000;

    internal static void ValidateInspectDetail(string detail, int maxStructureItems)
    {
        if (detail is not ("summary" or "structures"))
            throw new InputException("detail must be summary or structures.");
        if (maxStructureItems is < 1 or > 1000)
            throw new InputException("maxStructureItems must be 1..1000.");
    }

    // detail=summary keeps the original inspect items unchanged. detail=structures adds
    // bounded listings after the same items: defined names once, then per worksheet a
    // structure summary with complete counts followed by tables, merged areas, data
    // validations and images (each category capped at maxStructureItems with explicit truncation).
    public IEnumerable<object> InspectDetail(string detail, int maxStructureItems, CancellationToken ct)
    {
        ValidateInspectDetail(detail, maxStructureItems);
        if (delimited is not null && detail != "summary")
            throw new InputException("detail=structures does not apply to a CSV file: it has no defined names, tables, merged areas or validations.");
        int index = 0;
        bool namesListed = detail == "summary";
        foreach (var item in Inspect(ct))
        {
            if (index < UnsupportedSheets.Count)
            {
                index++;
                yield return item;
                continue;
            }
            if (!namesListed)
            {
                namesListed = true;
                foreach (var name in DefinedNames(maxStructureItems, ct))
                    yield return name;
            }
            yield return item;
            if (detail == "summary")
                continue;
            var sheet = Sheets[index - UnsupportedSheets.Count];
            index++;
            foreach (var structure in SheetStructures(sheet, maxStructureItems, ct))
                yield return structure;
        }
        if (!namesListed)
            foreach (var name in DefinedNames(maxStructureItems, ct))
                yield return name;
    }

    static (string Text, bool Truncated) Clip(string text) => text.Length <= MaxStructureText ? (text, false) : (text[..MaxStructureText], true);

    static bool Flag(string? value) => value is "1" or "true";

    static void AddText(Dictionary<string, object?> item, string name, string? text)
    {
        if (text is null)
            return;
        var (clipped, truncated) = Clip(text);
        item[name] = clipped;
        if (truncated)
        {
            item[name + "Truncated"] = true;
            item[name + "Length"] = text.Length;
        }
    }

    IEnumerable<object> DefinedNames(int max, CancellationToken ct)
    {
        var workbook = Load(zip, "xl/workbook.xml").Root!;
        string?[] sheetNames = workbook.Element(S + "sheets")?.Elements(S + "sheet").Select(s => (string?)s.Attribute("name")).ToArray() ?? [];
        var names = workbook.Element(S + "definedNames")?.Elements(S + "definedName").ToList() ?? [];
        int listed = Math.Min(names.Count, max);
        yield return new
        {
            structure = "definedNames",
            count = names.Count,
            listed,
            truncated = listed < names.Count
        };
        foreach (var name in names.Take(listed))
        {
            ct.ThrowIfCancellationRequested();
            string? text = (string?)name.Attribute("name");
            int? local = int.TryParse((string?)name.Attribute("localSheetId"), out int id) ? id : null;
            var item = new Dictionary<string, object?>
            {
                ["structure"] = "definedName",
                ["name"] = text,
                ["scope"] = local is null ? "workbook" : local >= 0 && local < sheetNames.Length ? sheetNames[local.Value] : null
            };
            if (local is not null)
                item["localSheetId"] = local;
            if (local is not null && (local < 0 || local >= sheetNames.Length))
                item["scopeStatus"] = "localSheetId does not match a sheet in workbook order";
            item["hidden"] = Flag((string?)name.Attribute("hidden"));
            item["builtIn"] = text?.StartsWith("_xlnm.", StringComparison.Ordinal) == true;
            AddText(item, "reference", name.Value);
            yield return item;
        }
    }

    IEnumerable<object> SheetStructures(SheetInfo sheet, int max, CancellationToken ct)
    {
        var merged = new List<object>();
        var validations = new List<object>();
        int mergedCount = 0, validationCount = 0, x14Count = 0;
        using (var reader = Reader(zip.GetEntry(sheet.Part)!.Open()))
        {
            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName is not ("mergeCell" or "dataValidation"))
                    continue;
                if (reader.LocalName == "mergeCell")
                {
                    if (reader.NamespaceURI != S.NamespaceName)
                        continue;
                    if (++mergedCount <= max)
                    {
                        var item = new Dictionary<string, object?> { ["sheet"] = sheet.Name, ["structure"] = "mergedArea" };
                        AddText(item, "ref", reader.GetAttribute("ref"));
                        item["locator"] = sheet.Part + "#" + item["ref"];
                        merged.Add(item);
                    }
                }
                else if (reader.NamespaceURI == S.NamespaceName || reader.NamespaceURI == X14)
                {
                    bool x14 = reader.NamespaceURI == X14;
                    validationCount++;
                    if (x14)
                        x14Count++;
                    if (validationCount <= max)
                        validations.Add(Validation(reader, sheet.Name, x14));
                }
            }
        }
        var tables = new List<object>();
        int tableCount = 0;
        foreach (var relation in Relationships(zip, sheet.Part).Where(r => ((string?)r.Attribute("Type"))?.EndsWith("/table", StringComparison.Ordinal) == true))
        {
            ct.ThrowIfCancellationRequested();
            if (++tableCount <= max)
                tables.Add(Table(sheet, relation));
        }
        var (images, inCells, floating) = ImageStructures(sheet, max, ct);
        yield return new
        {
            sheet = sheet.Name,
            structure = "summary",
            tables = new { count = tableCount, listed = tables.Count, truncated = tables.Count < tableCount },
            mergedAreas = new { count = mergedCount, listed = merged.Count, truncated = merged.Count < mergedCount },
            dataValidations = new { count = validationCount, listed = validations.Count, truncated = validations.Count < validationCount, worksheet = validationCount - x14Count, x14Extension = x14Count },
            images = new { count = inCells + floating, listed = images.Count, truncated = images.Count < inCells + floating, inCells, floating }
        };
        foreach (var item in tables.Concat(merged).Concat(validations).Concat(images))
            yield return item;
    }

    static object Validation(XmlReader reader, string sheet, bool x14)
    {
        var item = new Dictionary<string, object?>
        {
            ["sheet"] = sheet,
            ["structure"] = "dataValidation",
            ["source"] = x14 ? "x14 extension" : "worksheet",
            ["type"] = reader.GetAttribute("type") ?? "none"
        };
        if (reader.GetAttribute("operator") is string op)
            item["operator"] = op;
        item["allowBlank"] = Flag(reader.GetAttribute("allowBlank"));
        // OOXML showDropDown=1 means Excel hides the in-cell list arrow.
        if (reader.GetAttribute("showDropDown") is string dropDown)
            item["showDropDownAttribute"] = dropDown;
        string? sqref = reader.GetAttribute("sqref");
        string? formula1 = null, formula2 = null;
        using (var validation = reader.ReadSubtree())
        {
            string? container = null;
            while (validation.Read())
            {
                if (validation.NodeType != XmlNodeType.Element)
                    continue;
                if (validation.LocalName is "formula1" or "formula2")
                {
                    container = validation.LocalName;
                    if (!x14)
                    {
                        string text = BoundedElementText(validation);
                        if (container == "formula1") formula1 = text; else formula2 = text;
                    }
                }
                else if (x14 && validation.LocalName == "f" && validation.NamespaceURI == XM)
                {
                    string text = BoundedElementText(validation);
                    if (container == "formula1") formula1 = text; else if (container == "formula2") formula2 = text;
                }
                else if (x14 && validation.LocalName == "sqref" && validation.NamespaceURI == XM)
                    sqref = BoundedElementText(validation);
            }
        }
        AddText(item, "sqref", sqref);
        AddText(item, "formula1", formula1);
        AddText(item, "formula2", formula2);
        return item;
    }

    object Table(SheetInfo sheet, XElement relation)
    {
        try
        {
            string part = Resolve(sheet.Part, relation);
            var root = Load(zip, part).Root;
            if (root?.Name != S + "table")
                throw Unsupported("Table part root is outside the supported transitional OpenXML subset.");
            var item = new Dictionary<string, object?>
            {
                ["sheet"] = sheet.Name,
                ["structure"] = "table",
                ["name"] = (string?)root.Attribute("name"),
                ["displayName"] = (string?)root.Attribute("displayName")
            };
            AddText(item, "ref", (string?)root.Attribute("ref"));
            item["headerRow"] = ((string?)root.Attribute("headerRowCount") ?? "1") != "0";
            item["totalsRow"] = int.TryParse((string?)root.Attribute("totalsRowCount"), out int totals) && totals > 0;
            item["columnCount"] = root.Element(S + "tableColumns")?.Elements(S + "tableColumn").Count() ?? 0;
            item["locator"] = part;
            return item;
        }
        catch (Exception e) when (e is FoliraException or InvalidDataException or XmlException)
        {
            return new { sheet = sheet.Name, structure = "table", supported = false, reason = e is FoliraException ? e.Message : "Table part is missing or not well-formed XML." };
        }
    }
}
