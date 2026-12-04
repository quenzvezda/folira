using System.ComponentModel.DataAnnotations;
using System.Globalization;
using System.Xml.Linq;

namespace Folira;

// Lower-case property names are intentional: the MCP input schema and JSON agree.
// type: list | whole | decimal | date. comparison (not for list): between | notBetween |
// equal | notEqual | greaterThan | lessThan | greaterThanOrEqual | lessThanOrEqual.
public record ValidationInput(string range, [property: AllowedValues("list", "whole", "decimal", "date")] string type, string[]? list = null, [property: RuleComparisons] string comparison = "between", double? value1 = null, double? value2 = null,
    string? date1 = null, string? date2 = null, bool allowBlank = true, string? errorMessage = null);
// type: cellValue (comparison, value1[, value2], fill and/or fontColor) | colorScale (2 or 3 colors).
public record ConditionalFormatInput(string range, [property: AllowedValues("cellValue", "colorScale")] string type, [property: RuleComparisons] string comparison = "greaterThan", double? value1 = null, double? value2 = null,
    string? fill = null, string? fontColor = null, string[]? colors = null);
public record HyperlinkInput(string address, string url, string? tooltip = null);

// Writes the bounded subset of validations, conditional formats and hyperlinks that the
// inspector reads. New elements are inserted in worksheet schema order; nothing existing
// is rewritten, and overlapping validations or existing cell hyperlinks are refused.
public static partial class PackageWriter
{
    const int MaxRulesPerSheet = 64;
    const int MaxHyperlinksPerSheet = 1000;

    static readonly string[] worksheetOrder =
    [
        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges",
        "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting",
        "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
        "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
        "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"
    ];

    static readonly string[] comparisons = AllowedValueSets.Values(new RuleComparisonsAttribute());

    // Inserts a worksheet child before the first sibling that the schema orders after it;
    // markup-compatibility wrappers and other namespaces are skipped when comparing.
    internal static void InsertOrdered(XElement worksheet, XElement child)
    {
        int index = Array.IndexOf(worksheetOrder, child.Name.LocalName);
        var later = worksheet.Elements().FirstOrDefault(e => e.Name.Namespace == S && Array.IndexOf(worksheetOrder, e.Name.LocalName) > index);
        if (later is null)
            worksheet.Add(child);
        else
            later.AddBeforeSelf(child);
    }

    static (int C1, int R1, int C2, int R2) RuleRange(string range, string what)
    {
        Require(range is not null && SharedFormulaTranslator.TryRange(range, out _), what + " range must be one A1 or A1:B2 rectangle");
        SharedFormulaTranslator.TryRange(range, out var area);
        return area;
    }

    static string RuleColor(string? value, string what)
    {
        Require(value is not null && value.Length == 6 && value.All(Uri.IsHexDigit), what + " must be six hex RGB digits");
        return "FF" + value!.ToUpperInvariant();
    }

    static string Number(double? value, string what)
    {
        Require(value is not null && double.IsFinite(value.Value), what + " requires a finite number");
        return N(value!.Value);
    }

    static string DateSerial(string? value, bool date1904, string what)
    {
        Require(value is { Length: 10 } && DateOnly.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out _), what + " requires a yyyy-MM-dd date");
        var date = DateOnly.ParseExact(value!, "yyyy-MM-dd", CultureInfo.InvariantCulture);
        if (date1904)
        {
            Require(date >= new DateOnly(1904, 1, 1), what + " must not precede 1904-01-01 in the 1904 date system");
            return (date.DayNumber - new DateOnly(1904, 1, 1).DayNumber).ToString(CultureInfo.InvariantCulture);
        }
        // Serials from 1900-03-01 onward avoid Excel's fictional 1900-02-29.
        Require(date >= new DateOnly(1900, 3, 1), what + " must not precede 1900-03-01");
        return (date.DayNumber - new DateOnly(1899, 12, 30).DayNumber).ToString(CultureInfo.InvariantCulture);
    }

    static bool AllowedHyperlink(string? target)
    {
        if (string.IsNullOrEmpty(target) || target.Length > 2048 || target.Any(c => c <= ' ' || c == '\u007f'))
            return false;
        if (!Uri.TryCreate(target, UriKind.Absolute, out var uri))
            return false;
        return uri.Scheme == "mailto" || uri.Scheme is "http" or "https" && uri.Host.Length > 0;
    }

    static IEnumerable<(int C1, int R1, int C2, int R2)> Sqref(string? text)
        => (text ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(r => SharedFormulaTranslator.TryRange(r, out var a) ? a : (0, 0, 0, 0)).Where(a => a.Item1 > 0);

    static bool Overlaps((int C1, int R1, int C2, int R2) a, (int C1, int R1, int C2, int R2) b)
        => a.C1 <= b.C2 && b.C1 <= a.C2 && a.R1 <= b.R2 && b.R1 <= a.R2;

    static void ApplyRules(XDocument sheet, SheetInput request, WorkbookStyles styles, XDocument sheetRels, bool date1904)
    {
        var root = sheet.Root!;
        Require((request.validations?.Length ?? 0) <= MaxRulesPerSheet && (request.conditionalFormats?.Length ?? 0) <= MaxRulesPerSheet && (request.hyperlinks?.Length ?? 0) <= MaxHyperlinksPerSheet,
            $"Per sheet at most {MaxRulesPerSheet} validations, {MaxRulesPerSheet} conditional formats and {MaxHyperlinksPerSheet} hyperlinks");
        if (request.validations is { Length: > 0 })
        {
            var existing = sheet.Descendants().Where(e => e.Name.LocalName == "dataValidation")
                .SelectMany(v => Sqref((string?)v.Attribute("sqref") ?? v.Elements().FirstOrDefault(x => x.Name.LocalName == "sqref")?.Value)).ToList();
            var container = root.Element(S + "dataValidations");
            if (container is null)
            {
                container = E(S, "dataValidations", new XAttribute("count", 0));
                InsertOrdered(root, container);
            }
            foreach (var input in request.validations)
            {
                ArgumentNullException.ThrowIfNull(input);
                var area = RuleRange(input.range, "Validation");
                Require(!existing.Any(e => Overlaps(e, area)), "Validation range " + input.range + " overlaps an existing data validation; Excel allows one validation per cell");
                existing.Add(area);
                var validation = E(S, "dataValidation", new XAttribute("type", input.type));
                if (input.type == "list")
                {
                    Require(input.list is { Length: > 0 and <= 255 } && input.list.All(v => v is { Length: > 0 } && !v.Contains(',') && !v.Contains('"')), "List validations need 1..255 non-empty items without commas or double quotes");
                    string formula = "\"" + string.Join(",", input.list!) + "\"";
                    Require(formula.Length <= 257, "List validation items exceed Excel's 255-character limit");
                    validation.Add(E(S, "formula1", formula));
                }
                else
                {
                    Require(input.type is "whole" or "decimal" or "date", "Validation type must be list, whole, decimal or date.");
                    Require(comparisons.Contains(input.comparison), "Validation comparison must be one of " + string.Join(", ", comparisons) + ".");
                    validation.SetAttributeValue("operator", input.comparison);
                    bool pair = input.comparison is "between" or "notBetween";
                    string First() => input.type == "date" ? DateSerial(input.date1, date1904, "date1") : Number(input.value1, "value1");
                    string Second() => input.type == "date" ? DateSerial(input.date2, date1904, "date2") : Number(input.value2, "value2");
                    if (input.type == "whole")
                        Require(input.value1 is null || input.value1 % 1 == 0, "Whole-number validation bounds must be integers");
                    validation.Add(E(S, "formula1", First()));
                    if (pair)
                        validation.Add(E(S, "formula2", Second()));
                }
                if (input.allowBlank)
                    validation.SetAttributeValue("allowBlank", 1);
                validation.SetAttributeValue("showInputMessage", 1);
                validation.SetAttributeValue("showErrorMessage", 1);
                if (input.errorMessage is not null)
                {
                    Text(input.errorMessage);
                    Require(input.errorMessage.Length <= 225, "errorMessage max225 characters");
                    validation.SetAttributeValue("error", input.errorMessage);
                }
                validation.SetAttributeValue("sqref", input.range);
                container.Add(validation);
            }
            container.SetAttributeValue("count", container.Elements(S + "dataValidation").Count());
        }
        if (request.conditionalFormats is { Length: > 0 })
        {
            int priority = sheet.Descendants().Where(e => e.Name.LocalName == "cfRule").Select(e => (int?)e.Attribute("priority") ?? 0).DefaultIfEmpty(0).Max();
            foreach (var input in request.conditionalFormats)
            {
                ArgumentNullException.ThrowIfNull(input);
                RuleRange(input.range, "Conditional format");
                var rule = E(S, "cfRule", new XAttribute("type", input.type == "cellValue" ? "cellIs" : input.type));
                if (input.type == "cellValue")
                {
                    Require(comparisons.Contains(input.comparison), "Conditional format comparison must be one of " + string.Join(", ", comparisons) + ".");
                    Require(input.fill is not null || input.fontColor is not null, "A cellValue format needs fill and/or fontColor");
                    var dxf = E(S, "dxf",
                        input.fontColor is null ? null : E(S, "font", E(S, "color", new XAttribute("rgb", RuleColor(input.fontColor, "fontColor")))),
                        input.fill is null ? null : E(S, "fill", E(S, "patternFill", E(S, "bgColor", new XAttribute("rgb", RuleColor(input.fill, "fill"))))));
                    rule.SetAttributeValue("dxfId", styles.Dxf(dxf));
                    rule.SetAttributeValue("priority", ++priority);
                    rule.SetAttributeValue("operator", input.comparison);
                    rule.Add(E(S, "formula", Number(input.value1, "value1")));
                    if (input.comparison is "between" or "notBetween")
                        rule.Add(E(S, "formula", Number(input.value2, "value2")));
                }
                else
                {
                    Require(input.type == "colorScale", "Conditional format type must be cellValue or colorScale.");
                    Require(input.colors is { Length: 2 or 3 }, "A colorScale needs 2 or 3 colors");
                    rule.SetAttributeValue("priority", ++priority);
                    var scale = E(S, "colorScale", E(S, "cfvo", new XAttribute("type", "min")),
                        input.colors!.Length == 3 ? E(S, "cfvo", new XAttribute("type", "percentile"), new XAttribute("val", 50)) : null,
                        E(S, "cfvo", new XAttribute("type", "max")));
                    foreach (string color in input.colors)
                        scale.Add(E(S, "color", new XAttribute("rgb", RuleColor(color, "colors"))));
                    rule.Add(scale);
                }
                var block = E(S, "conditionalFormatting", new XAttribute("sqref", input.range), rule);
                var last = root.Elements(S + "conditionalFormatting").LastOrDefault();
                if (last is null) InsertOrdered(root, block); else last.AddAfterSelf(block);
            }
        }
        if (request.hyperlinks is { Length: > 0 })
        {
            Require(request.hyperlinks.Select(h => h?.address).Distinct(StringComparer.Ordinal).Count() == request.hyperlinks.Length, "Unique hyperlink addresses required");
            var container = root.Element(S + "hyperlinks");
            var linked = container?.Elements(S + "hyperlink").SelectMany(h => Sqref((string?)h.Attribute("ref"))).ToList() ?? [];
            if (container is null)
            {
                container = E(S, "hyperlinks");
                InsertOrdered(root, container);
            }
            if (root.GetNamespaceOfPrefix("r") != R && root.Attribute(XNamespace.Xmlns + "r") is null)
                root.SetAttributeValue(XNamespace.Xmlns + "r", R.NamespaceName);
            foreach (var input in request.hyperlinks)
            {
                ArgumentNullException.ThrowIfNull(input);
                var cell = ReadingPackage.Address(input.address);
                Require(AllowedHyperlink(input.url), "Hyperlinks must be absolute http, https or mailto URLs of at most 2048 characters without whitespace; they are written as relationships and never fetched");
                Require(!linked.Any(l => SharedFormulaTranslator.Contains(l, cell)), "Cell " + input.address + " already has a hyperlink; changing existing hyperlinks is outside targeted editing");
                if (input.tooltip is not null)
                {
                    Text(input.tooltip);
                    Require(input.tooltip.Length <= 255, "tooltip max255 characters");
                }
                string id;
                int n = 1;
                do { id = "foliraLink" + n++; } while (sheetRels.Root!.Elements().Any(e => (string?)e.Attribute("Id") == id));
                sheetRels.Root.Add(E(P, "Relationship", new XAttribute("Id", id), new XAttribute("Type", Relationship + "hyperlink"), new XAttribute("Target", input.url), new XAttribute("TargetMode", "External")));
                container.Add(E(S, "hyperlink", new XAttribute("ref", input.address), new XAttribute(R + "id", id), input.tooltip is null ? null : new XAttribute("tooltip", input.tooltip)));
            }
        }
    }
}
