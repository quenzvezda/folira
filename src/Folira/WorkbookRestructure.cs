using System.ComponentModel.DataAnnotations;
using ModelContextProtocol;
using System.ComponentModel;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Lower-case property names are intentional: the MCP input schema and JSON agree.
// type: addSheet | renameSheet | deleteSheet | moveSheet | insertRows | deleteRows |
//       insertColumns | deleteColumns | mergeCells | unmergeCells | autoFitRows | autoFitColumns
public record RestructureOperation([property: AllowedValues("addSheet", "renameSheet", "deleteSheet", "moveSheet", "insertRows", "deleteRows", "insertColumns", "deleteColumns", "mergeCells", "unmergeCells", "autoFitRows", "autoFitColumns")] string type, string? sheet = null, string? name = null, string? before = null, string? after = null, int? row = null, int? column = null, int? count = null, string? range = null);

// Input validation and the pre-activation package checks for restructure_workbook.
// Structural edits run in native Excel so that formulas, defined names, tables and
// other references are adjusted by Excel itself rather than by hand-written OpenXML.
public static class WorkbookRestructure
{
    public const int MaxOperations = 32;
    public const int MaxRowCount = 10_000;
    public const int MaxColumnCount = 1_000;
    const int MaxRows = 1_048_576;
    const int MaxColumns = 16_384;

    sealed class SheetState(string name, bool worksheet, bool visible, string? part)
    {
        public string Name { get; set; } = name;
        public bool Worksheet { get; } = worksheet;
        public bool Visible { get; } = visible;
        public string? Part { get; } = part;
    }

    static FoliraException Invalid(int index, string reason) =>
        new("invalid_operation", $"Operation {index}: {reason}.", "Use the documented restructure_workbook operation schema; inspect_workbook lists sheet names.");

    static bool ValidSheetName(string? name) =>
        name is { Length: >= 1 and <= 31 }
        && name.IndexOfAny([':', '\\', '/', '?', '*', '[', ']']) < 0
        && !name.StartsWith('\'') && !name.EndsWith('\'')
        && !name.Any(char.IsControl)
        && !name.Equals("History", StringComparison.OrdinalIgnoreCase);

    // Shape checks that need no document access.
    public static void Validate(RestructureOperation[]? operations)
    {
        if (operations is null || operations.Length is < 1 or > MaxOperations)
            throw new FoliraException("invalid_operation", $"Supply 1..{MaxOperations} operations.", "Split larger restructures into several revision-checked calls.");
        for (int i = 0; i < operations.Length; i++)
        {
            var op = operations[i] ?? throw Invalid(i, "operation is null");
            void Require(bool condition, string reason) { if (!condition) throw Invalid(i, reason); }
            void Sheet(string? value, string field) => Require(ValidSheetName(value), field + " must be a valid Excel sheet name (1-31 characters, no : \\ / ? * [ ])");
            void Unused(params (object? Value, string Field)[] fields)
            {
                foreach (var (value, field) in fields) Require(value is null, field + " is not used by " + op.type);
            }
            switch (op.type)
            {
                case "addSheet":
                    Sheet(op.name, "name");
                    Require(op.before is null || op.after is null, "use at most one of before/after");
                    if (op.before is not null) Sheet(op.before, "before");
                    if (op.after is not null) Sheet(op.after, "after");
                    Unused((op.sheet, "sheet"), (op.row, "row"), (op.column, "column"), (op.count, "count"), (op.range, "range"));
                    break;
                case "renameSheet":
                    Sheet(op.sheet, "sheet");
                    Sheet(op.name, "name");
                    Unused((op.before, "before"), (op.after, "after"), (op.row, "row"), (op.column, "column"), (op.count, "count"), (op.range, "range"));
                    break;
                case "deleteSheet":
                    Sheet(op.sheet, "sheet");
                    Unused((op.name, "name"), (op.before, "before"), (op.after, "after"), (op.row, "row"), (op.column, "column"), (op.count, "count"), (op.range, "range"));
                    break;
                case "moveSheet":
                    Sheet(op.sheet, "sheet");
                    Require((op.before is null) != (op.after is null), "supply exactly one of before/after");
                    Sheet(op.before ?? op.after, op.before is null ? "after" : "before");
                    Unused((op.name, "name"), (op.row, "row"), (op.column, "column"), (op.count, "count"), (op.range, "range"));
                    break;
                case "insertRows":
                case "deleteRows":
                case "autoFitRows":
                    {
                        Sheet(op.sheet, "sheet");
                        int count = op.count ?? 1;
                        Require(op.row is >= 1 and <= MaxRows, "row must be 1.." + MaxRows);
                        Require(count is >= 1 and <= MaxRowCount, "count must be 1.." + MaxRowCount + " rows");
                        Require((long)op.row!.Value + count - 1 <= MaxRows, "rows must stay inside the worksheet");
                        Unused((op.name, "name"), (op.before, "before"), (op.after, "after"), (op.column, "column"), (op.range, "range"));
                        break;
                    }
                case "insertColumns":
                case "deleteColumns":
                case "autoFitColumns":
                    {
                        Sheet(op.sheet, "sheet");
                        int count = op.count ?? 1;
                        Require(op.column is >= 1 and <= MaxColumns, "column must be 1.." + MaxColumns + " (1 = A)");
                        Require(count is >= 1 and <= MaxColumnCount, "count must be 1.." + MaxColumnCount + " columns");
                        Require((long)op.column!.Value + count - 1 <= MaxColumns, "columns must stay inside the worksheet");
                        Unused((op.name, "name"), (op.before, "before"), (op.after, "after"), (op.row, "row"), (op.range, "range"));
                        break;
                    }
                case "mergeCells":
                case "unmergeCells":
                    {
                        Sheet(op.sheet, "sheet");
                        Require(op.range is not null && op.range.Contains(':'), "range must be an A1:B2 rectangle");
                        (int C1, int R1, int C2, int R2) rectangle;
                        try { rectangle = ReadingPackage.Rectangle(op.range!); }
                        catch (ArgumentException) { throw Invalid(i, "range must be an A1:B2 rectangle of at most 20000 cells"); }
                        Require(op.type == "unmergeCells" || rectangle.C1 != rectangle.C2 || rectangle.R1 != rectangle.R2, "mergeCells needs at least two cells");
                        Unused((op.name, "name"), (op.before, "before"), (op.after, "after"), (op.row, "row"), (op.column, "column"), (op.count, "count"));
                        break;
                    }
                default:
                    throw Invalid(i, "unknown type; use addSheet, renameSheet, deleteSheet, moveSheet, insertRows, deleteRows, insertColumns, deleteColumns, mergeCells, unmergeCells, autoFitRows or autoFitColumns");
            }
        }
    }

    // Runs before Office activation on the immutable snapshot. Applies the union of the
    // native content refusals, then replays the sheet operations against the package's
    // sheet list. Returns the workbook calculation mode to restore on save.
    internal static int Preflight(string path, IReadOnlyList<RestructureOperation> operations)
    {
        RenderService.Preflight(path, true);
        int saveCalculation = NativeExcel.Preflight(path, true);
        using var zip = ReadingPackage.Open(path);
        var workbook = ReadingPackage.Load(zip, "xl/workbook.xml");
        if (workbook.Root!.Element(ReadingPackage.S + "workbookProtection") is not null)
            throw new FoliraException("unsupported_protection", "Workbook structure protection is present; restructuring never removes or bypasses protection.", "Unprotect the workbook in Excel and save an unprotected working copy first.");
        var relations = ReadingPackage.Relationships(zip, "xl/workbook.xml");
        var sheets = new List<SheetState>();
        foreach (var sheet in workbook.Root.Element(ReadingPackage.S + "sheets")?.Elements(ReadingPackage.S + "sheet") ?? [])
        {
            string name = (string?)sheet.Attribute("name") ?? throw new InvalidDataException("Sheet name missing");
            string? id = (string?)sheet.Attribute(ReadingPackage.R + "id");
            var relation = relations.FirstOrDefault(r => (string?)r.Attribute("Id") == id);
            bool worksheet = ((string?)relation?.Attribute("Type"))?.EndsWith("/worksheet", StringComparison.Ordinal) == true;
            string? part = worksheet ? ReadingPackage.Resolve("xl/workbook.xml", relation!) : null;
            bool visible = (string?)sheet.Attribute("state") is null or "visible";
            sheets.Add(new(name, worksheet, visible, part));
        }
        Replay(zip, sheets, operations);
        return saveCalculation;
    }

    static void Replay(System.IO.Compression.ZipArchive zip, List<SheetState> sheets, IReadOnlyList<RestructureOperation> operations)
    {
        var protectedParts = new Dictionary<string, bool>(StringComparer.Ordinal);
        for (int i = 0; i < operations.Count; i++)
        {
            var op = operations[i];
            SheetState? Find(string? name) => name is null ? null : sheets.FirstOrDefault(s => s.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
            SheetState Existing(string? name, string field) => Find(name) ?? throw Invalid(i, field + " does not name a sheet at this point in the sequence");
            switch (op.type)
            {
                case "addSheet":
                    {
                        if (Find(op.name) is not null) throw Invalid(i, "a sheet with this name already exists");
                        int position = op.before is not null ? sheets.IndexOf(Existing(op.before, "before"))
                            : op.after is not null ? sheets.IndexOf(Existing(op.after, "after")) + 1
                            : sheets.Count;
                        sheets.Insert(position, new(op.name!, true, true, null));
                        break;
                    }
                case "renameSheet":
                    {
                        var target = Existing(op.sheet, "sheet");
                        var clash = Find(op.name);
                        if (clash is not null && clash != target) throw Invalid(i, "a sheet with the new name already exists");
                        target.Name = op.name!;
                        break;
                    }
                case "deleteSheet":
                    {
                        var target = Existing(op.sheet, "sheet");
                        sheets.Remove(target);
                        if (!sheets.Any(s => s.Visible)) throw Invalid(i, "a workbook must keep at least one visible sheet");
                        break;
                    }
                case "moveSheet":
                    {
                        var target = Existing(op.sheet, "sheet");
                        var anchor = Existing(op.before ?? op.after, op.before is null ? "after" : "before");
                        if (anchor == target) throw Invalid(i, "a sheet cannot be moved relative to itself");
                        sheets.Remove(target);
                        sheets.Insert(sheets.IndexOf(anchor) + (op.before is null ? 1 : 0), target);
                        break;
                    }
                default:
                    {
                        var target = Existing(op.sheet, "sheet");
                        if (!target.Worksheet) throw Invalid(i, "row, column and merge operations require a worksheet, not a chart or dialog sheet");
                        if (target.Part is not null)
                        {
                            if (!protectedParts.TryGetValue(target.Part, out bool isProtected))
                                protectedParts[target.Part] = isProtected = HasSheetProtection(zip, target.Part);
                            if (isProtected)
                                throw new FoliraException("unsupported_protection", $"Operation {i}: the target worksheet is protected; restructuring never removes or bypasses protection.", "Unprotect the sheet in Excel and save an unprotected working copy first.");
                        }
                        break;
                    }
            }
        }
    }

    // Streams the worksheet part; sheetProtection follows sheetData, so large sheets
    // are scanned without materializing their XML.
    static bool HasSheetProtection(System.IO.Compression.ZipArchive zip, string part)
    {
        var entry = zip.GetEntry(part) ?? throw new InvalidDataException("Missing worksheet part");
        using var reader = ReadingPackage.Reader(entry.Open());
        while (reader.Read())
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheetProtection" && reader.NamespaceURI == ReadingPackage.S.NamespaceName)
                return true;
        return false;
    }
}

public partial class Tools
{
    const string RestructurePreservation = "Native Excel save of a disposable copy: Excel adjusts formulas, defined names, tables, conditional formats, validation and chart references itself. The saved package XML may be normalized (shared strings, styles, part names, extension elements); there is no byte-level or general feature-preservation guarantee. A normalized package can contain structures outside edit_workbook's targeted-edit subset, which edit_workbook then refuses.";

    [McpServerTool(Name = "restructure_workbook", Title = "Restructure workbook",
        ReadOnly = false, Destructive = true, Idempotent = false, OpenWorld = false)]
    [Description("Apply ordered sheet, row, column, merge and AutoFit operations to an XLSX in native Excel on a "
        + "disposable copy, which adjusts formulas, names and tables; publish to outputPath. "
        + "AutoFit skips merged cells. "
        + "expectedRevision is required; revising the same path needs overwrite=true and keeps a "
        + "checkpoint. Reports formula errors and which ones it introduced.")]
    public Task<CallToolResult> RestructureWorkbook(string path, string outputPath, string expectedRevision, RestructureOperation[] operations, bool overwrite = false, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => WriteGuard(async () =>
        {
            WorkbookRestructure.Validate(operations);
            JsonElement native = default;
            object published = await Writes.Write(outputPath, ".xlsx", path, expectedRevision, overwrite, cancellationToken,
                async (snapshot, staged) => native = await nativeExcel.RestructureAsync(snapshot!, staged, operations, cancellationToken));
            var result = JsonSerializer.SerializeToNode(published)!.AsObject();
            var restructure = JsonSerializer.SerializeToNode(native)!.AsObject();
            restructure.Remove("success");
            restructure.Remove("commandId");
            result["calculation"] = "Native Excel CalculateFullRebuild before and after the operations; formula caches in the output are fresh internal results. External values are not refreshed.";
            result["restructure"] = restructure;
            result["preservation"] = RestructurePreservation;
            return result;
        }, progress);
}
