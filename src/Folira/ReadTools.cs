using System.ComponentModel;
using ModelContextProtocol;
using System.ComponentModel.DataAnnotations;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// The read tools agents see: one tool per task for every readable file type. Each one asks
// ReadFormats which family the file belongs to and hands the call to that family's branch
// (InspectWorkbook, ReadWord, SearchValues, ...), so paging, revision checks and results
// stay exactly those of the branch. An argument of another family is refused, never ignored.
public partial class Tools
{
    const string OtherTypeAction = "Omit arguments of the other file type; the tool description says which parameters belong to workbooks and which to Word documents.";

    // route checks the arguments and returns the read itself. Between the two, a legacy
    // .xls/.xlsb/.doc source is converted through Office, or HTML without Office (or found in the
    // conversion cache) asynchronously, with progress reports, so a refused argument never starts
    // a conversion and the server keeps serving other requests meanwhile. The snapshot stays
    // pinned during the read.
    async Task<CallToolResult> RouteAsync(IProgress<ProgressNotificationValue>? progress, CancellationToken ct, (string Path, string? Revision)[] sources, Func<Func<CallToolResult>> route)
    {
        using var progressScope = NativeProgress.Begin(progress);
        var pins = new List<IDisposable>();
        try
        {
            var read = route();
            foreach (var (path, revision) in sources)
                if (await conversions.PrepareAsync(path, revision, ct) is { } pin) pins.Add(pin);
            return read();
        }
        catch (Exception e) { return Contract.Result(Guid.NewGuid().ToString("N"), error: e); }
        finally { foreach (var pin in pins) pin.Dispose(); }
    }

    ReadFormat FormatOf(string path, string supported = ReadFormats.Supported) => ReadFormats.Of(policy.Authorize(path), supported);

    // The action of a refused argument of the other file type: HTML gets its own explanation.
    string OtherType(string path) => LegacyConversions.IsHtml(policy.Authorize(path)) ? ReadFormats.HtmlAction : OtherTypeAction;

    // Tools that read workbooks only refuse a Word document with a pointer to the tool that reads it.
    void WorkbookOnly(string path, string tool, string action)
    {
        if (FormatOf(path, ReadFormats.Workbooks) != ReadFormat.Workbook)
            throw new InputException($"{tool} reads workbooks only, not {ReadFormats.Describe(ReadFormat.Word, path)}.", LegacyConversions.IsHtml(policy.Authorize(path)) ? ReadFormats.HtmlAction : action);
    }

    // The csv override belongs to .csv/.tsv files; elsewhere it is refused like any argument
    // of another file type. Its values are checked before the file is read.
    static void CheckCsv(string path, string target, CsvOptions? csv)
    {
        ReadFormats.Refuse(target, "Omit csv; it overrides delimiter and encoding detection of .csv and .tsv files.", ("csv", csv is not null && !ReadFormats.IsDelimited(path)));
        csv?.Validate();
    }

    // Top-level sheet of a workbook read: the worksheet of every range that names none, as a new
    // array so the caller's stays as it was. It runs before the query digest is computed, so a
    // continuation is bound to the worksheets read, not to where they were named.
    static RangeSelection[] WithDefaultSheet(RangeSelection[]? ranges, string sheet)
    {
        static string Clip(string text) => text.Length > 64 ? text[..64] + "..." : text;
        if (ranges is null or { Length: 0 })
            throw new InputException($"ranges is required with sheet \"{Clip(sheet)}\": sheet names the worksheet, ranges its cells.",
                $"Keep sheet \"{Clip(sheet)}\" and add for example ranges:[{{range:\"A1:D60\"}}]; inspect gives the stored cell area of each worksheet.");
        for (int i = 0; i < ranges.Length; i++)
            if (ranges[i]?.Sheet is { } named && named != sheet)
                throw new InputException($"sheet \"{Clip(sheet)}\" and ranges[{i}].sheet \"{Clip(named)}\" name different worksheets.",
                    "Omit the top-level sheet and name the worksheet in each range; the top-level sheet is only the default for ranges without one.");
        return ranges.Select(r => r is null ? r! : r with { Sheet = sheet }).ToArray();
    }

    [McpServerTool(Name = "inspect", Title = "Inspect workbook or document",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Start here. Workbook (.xlsx/.xlsm/.xls/.xlsb): worksheets, visibility, stored-cell bounding box; "
        + "detail=structures adds defined names, tables, merges and validations (maxStructureItems each). "
        + ".csv/.tsv: one text sheet csv, delimiter and encoding. "
        + "Word (.docx/.docm/.doc): heading outline with locator, block (read startBlock), level, text; maxLevel "
        + "filters.")]
    public Task<CallToolResult> Inspect(string path,
        [AllowedValues("summary", "structures")] string detail = "summary", int maxStructureItems = 200,
        int maxLevel = 9,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var format = FormatOf(path);
            string target = ReadFormats.Describe(format, path);
            CheckCsv(path, target, csv);
            if (format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherTypeAction, ("maxLevel", maxLevel != 9));
                if (ReadFormats.IsDelimited(path))
                    ReadFormats.Refuse(target + ": it has no defined names, tables, merged areas or validations", "Omit detail and maxStructureItems for a CSV file.", ("detail=structures", detail != "summary"), ("maxStructureItems", maxStructureItems != 200));
                return () => InspectWorkbook(path, pageSize, continuation, expectedRevision, cancellationToken, detail, maxStructureItems, csv);
            }
            ReadFormats.Refuse(target, OtherType(path), ("detail", detail != "summary"), ("maxStructureItems", maxStructureItems != 200));
            return () => ReadWordOutline(path, maxLevel, pageSize, continuation, expectedRevision, cancellationToken);
        });

    [McpServerTool(Name = "read", Title = "Read workbook or document",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Stored content, never recalculated. Workbook: ranges (1-8; sheet optional if only one; .csv/.tsv: "
        + "sheet csv), skipBlanks; part=comments with sheet. Word (.docx/.docm/.doc): "
        + "startBlock, count, includeRuns, includeRevisions, skipEmpty; part comments, headers, footers, notes, "
        + "related. format: table (default), detailed, compact (workbooks). Paged; maxPageBytes.")]
    public Task<CallToolResult> Read(string path,
        [ReadParts] string part = "body",
        RangeSelection[]? ranges = null, string? sheet = null, [RangeFormats] string format = "table", bool skipBlanks = false,
        [PageBytes, Description("Default 20000 for ranges; else 40000, soft.")] int? maxPageBytes = null,
        int startBlock = 1, int count = 100, bool includeRuns = false, bool includeRevisions = false, bool skipEmpty = false,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var kind = FormatOf(path);
            string target = ReadFormats.Describe(kind, path);
            CheckCsv(path, target, csv);
            if (kind == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherTypeAction, ("startBlock", startBlock != 1), ("count", count != 100), ("includeRuns", includeRuns),
                    ("includeRevisions", includeRevisions), ("skipEmpty", skipEmpty));
                if (part == "comments")
                {
                    if (ReadFormats.IsDelimited(path))
                        throw new InputException($"part=comments does not apply to {target}: a CSV file has no comments.", "Read its cells with ranges.");
                    ReadFormats.Refuse(target + " with part=comments", "Omit range arguments when reading comments; name the worksheet with sheet.",
                        ("ranges", ranges is not null), ("format", format != "table"), ("skipBlanks", skipBlanks));
                    return () => ReadComments(path, sheet, pageSize, continuation, expectedRevision, cancellationToken, maxPageBytes);
                }
                if (part != "body")
                    throw new InputException($"part={part} does not apply to {target}.", "Workbooks have part=body (ranges) and part=comments.");
                if (sheet is not null) ranges = WithDefaultSheet(ranges, sheet);
                if (ranges is null)
                    throw new InputException("ranges is required to read a workbook: 1-8 {sheet, range} selections.", "Locate data with inspect, find_rows or search, then pass its ranges.");
                return () => ReadRanges(path, ranges, pageSize, continuation, expectedRevision, cancellationToken, format, skipBlanks, maxPageBytes ?? 20000, csv);
            }
            ReadFormats.Refuse(target, OtherType(path), ("ranges", ranges is not null), ("sheet", sheet is not null), ("skipBlanks", skipBlanks));
            // Word has format table (lean, default) and detailed; compact is a workbook format.
            ReadFormats.Refuse(target, "Use format table (default, lean) or detailed for a Word document.", ("format=compact", format == "compact"));
            if (part == "body")
                return () => ReadWord(path, startBlock, count, pageSize, continuation, expectedRevision, cancellationToken, includeRuns, includeRevisions, skipEmpty, maxPageBytes, format);
            ReadFormats.Refuse(target + " with part=" + part, "startBlock, count, includeRevisions and skipEmpty select main-body blocks; omit them for other parts.",
                ("startBlock", startBlock != 1), ("count", count != 100), ("includeRevisions", includeRevisions), ("skipEmpty", skipEmpty));
            string[]? kinds = part switch
            {
                "comments" => ["comment"],
                "headers" => ["header"],
                "footers" => ["footer"],
                "notes" => ["footnote", "endnote"],
                "related" => null,
                _ => throw new InputException("part must be body, comments, headers, footers, notes or related."),
            };
            return () => ReadWordParts(path, kinds, includeRuns, pageSize, continuation, expectedRevision, cancellationToken, maxPageBytes, format);
        });

    [McpServerTool(Name = "search", Title = "Search workbook or document text",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Find text when you do not know where it is. Workbook: stored values and formula caches of "
        + "all/given sheets; per-sheet counts, then cell locators with row context (headerRow, contextCells). "
        + "Word: paragraph text with locators and context, match contains or containsCaseInsensitive; "
        + "scope=all adds headers, footers, notes and comments.")]
    public Task<CallToolResult> Search(string path, string query,
        [ValueModes] string match = "containsCaseInsensitive",
        [Description("Default 200 for workbooks, 60 for Word.")] int? contextChars = null,
        [Description("Default 500 for workbooks, 100 for Word.")] int? maxMatches = null,
        string[]? sheets = null, int? headerRow = null, int contextCells = 8,
        [WordScopes] string scope = "body",
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var format = FormatOf(path);
            string target = ReadFormats.Describe(format, path);
            CheckCsv(path, target, csv);
            if (format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherTypeAction, ("scope", scope != "body"));
                return () => SearchValues(path, query, sheets, match, headerRow, contextCells, contextChars ?? 200, maxMatches ?? 500, pageSize, continuation, expectedRevision, cancellationToken, csv);
            }
            ReadFormats.Refuse(target, OtherType(path), ("sheets", sheets is not null), ("headerRow", headerRow is not null), ("contextCells", contextCells != 8));
            // Word search finds text inside paragraphs, so only the contains modes have a meaning there.
            string wordMatch = match switch
            {
                "contains" => "exact",
                "containsCaseInsensitive" => "ignoreCase",
                _ => throw new InputException($"match={match} does not apply to {target}: Word search finds text inside paragraphs.", "Use match contains (case-sensitive) or containsCaseInsensitive."),
            };
            return () => FindWordText(path, query, wordMatch, contextChars ?? 60, maxMatches ?? 100, scope, pageSize, continuation, expectedRevision, cancellationToken);
        });

    [McpServerTool(Name = "compare", Title = "Compare workbooks or documents",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Compare two files of one type; returns paged differences and both revisions. Workbook: "
        + "equally sized ranges left and right; mode value (decoded values, dates), raw (stored values, "
        + "types, formats) or formula. Word: main-body blocks by relative position from leftStartBlock/"
        + "rightStartBlock, count blocks. No recalculation or appearance.")]
    public Task<CallToolResult> Compare(string leftPath, string rightPath,
        RangeSelection? left = null, RangeSelection? right = null, [AllowedValues("value", "raw", "formula")] string mode = "value",
        int leftStartBlock = 1, int rightStartBlock = 1, int count = 100,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(leftPath, expectedLeftRevision), (rightPath, expectedRightRevision)], () =>
        {
            var format = FormatOf(leftPath);
            var other = FormatOf(rightPath);
            if (format != other)
                throw new InputException($"compare needs two files of the same type, not {ReadFormats.Describe(format, leftPath)} and {ReadFormats.Describe(other, rightPath)}.", "Compare two workbooks or two Word documents.");
            string target = ReadFormats.Describe(format, leftPath);
            // A workbook and a CSV file may be compared; csv applies to the side(s) that are CSV.
            CheckCsv(ReadFormats.IsDelimited(leftPath) ? leftPath : rightPath, ReadFormats.IsDelimited(leftPath) ? target : ReadFormats.Describe(other, rightPath), csv);
            if (format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherTypeAction, ("leftStartBlock", leftStartBlock != 1), ("rightStartBlock", rightStartBlock != 1), ("count", count != 100));
                if (left is null || right is null)
                    throw new InputException("left and right are required to compare workbooks: one {sheet, range} each, of the same size.");
                return () => CompareRanges(leftPath, left, rightPath, right, mode, pageSize, continuation, expectedLeftRevision, expectedRightRevision, cancellationToken, csv);
            }
            ReadFormats.Refuse(target, LegacyConversions.IsHtml(policy.Authorize(leftPath)) || LegacyConversions.IsHtml(policy.Authorize(rightPath)) ? ReadFormats.HtmlAction : OtherTypeAction,
                ("left", left is not null), ("right", right is not null), ("mode", mode != "value"));
            return () => CompareWord(leftPath, rightPath, leftStartBlock, rightStartBlock, count, pageSize, continuation, expectedLeftRevision, expectedRightRevision, cancellationToken);
        });
}
