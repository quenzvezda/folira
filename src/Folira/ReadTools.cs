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
    // pinned during the read. sheets, asked after route, says whether route chose the workbook
    // branch, which reads the tables of an HTML file from a snapshot of their own.
    async Task<CallToolResult> RouteAsync(IProgress<ProgressNotificationValue>? progress, CancellationToken ct, (string Path, string? Revision)[] sources, Func<Func<CallToolResult>> route, Func<bool>? sheets = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        var pins = new List<IDisposable>();
        try
        {
            var read = route();
            foreach (var (path, revision) in sources)
                if (await conversions.PrepareAsync(path, revision, ct, sheets?.Invoke() ?? false) is { } pin) pins.Add(pin);
            return read();
        }
        catch (Exception e) { return Contract.Result(Guid.NewGuid().ToString("N"), error: e); }
        finally { foreach (var pin in pins) pin.Dispose(); }
    }

    ReadFormat FormatOf(string path, string supported = ReadFormats.Supported) => ReadFormats.Of(policy.Authorize(path), supported);

    bool IsHtml(string path) => LegacyConversions.IsHtml(policy.Authorize(path));

    // The family that reads this call: HTML is a document, unless the call has workbook arguments;
    // then its tables are read as worksheets by the workbook branch.
    ReadFormat ViewOf(string path, bool workbookArguments) => workbookArguments && IsHtml(path) ? ReadFormat.Workbook : FormatOf(path);

    string Target(ReadFormat view, string path) => view == ReadFormat.Workbook && IsHtml(path) ? ReadFormats.HtmlTables(path) : ReadFormats.Describe(view, path);

    // The action of a refused argument of the other file type: HTML gets its own explanation.
    string OtherType(string path) => IsHtml(path) ? ReadFormats.HtmlAction : OtherTypeAction;

    // Tools that read workbooks only refuse a Word document with a pointer to the tool that reads
    // it. HTML passes: its tables are worksheets.
    void WorkbookOnly(string path, string tool, string action)
    {
        if (!IsHtml(path) && FormatOf(path, ReadFormats.Workbooks) != ReadFormat.Workbook)
            throw new InputException($"{tool} reads workbooks only, not {ReadFormats.Describe(ReadFormat.Word, path)}.", action);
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
    [Description("Start here. Workbook (.xlsx/.xlsm/.xls/.xlsb): worksheets, visibility, stored-cell area; "
        + "detail=structures adds defined names, tables, merges, validations, images. .csv/.tsv: one text sheet "
        + "csv. Word (.docx/.docm/.doc): headings with locator, block (read startBlock), level; maxLevel "
        + "filters. HTML: as Word; source.tables lists its tables as sheets.")]
    public Task<CallToolResult> Inspect(string path,
        [AllowedValues("summary", "structures")] string detail = "summary", int maxStructureItems = 200,
        int maxLevel = 9,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        bool sheets = false;
        return RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var format = ViewOf(path, detail == "structures");
            string target = Target(format, path);
            CheckCsv(path, target, csv);
            if (sheets = format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherType(path), ("maxLevel", maxLevel != 9));
                if (ReadFormats.IsDelimited(path))
                    ReadFormats.Refuse(target + ": it has no defined names, tables, merged areas or validations", "Omit detail and maxStructureItems for a CSV file.", ("detail=structures", detail != "summary"), ("maxStructureItems", maxStructureItems != 200));
                return () => InspectWorkbook(path, pageSize, continuation, expectedRevision, cancellationToken, detail, maxStructureItems, csv);
            }
            ReadFormats.Refuse(target, OtherType(path), ("detail", detail != "summary"), ("maxStructureItems", maxStructureItems != 200));
            return () => ReadWordOutline(path, maxLevel, pageSize, continuation, expectedRevision, cancellationToken);
        }, () => sheets);
    }

    [McpServerTool(Name = "read", Title = "Read workbook or document",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Stored content, never recalculated. Workbook: ranges (1-8; sheet optional if one; .csv: sheet "
        + "csv), skipBlanks; part=comments with sheet. Word: startBlock, count, includeRuns, "
        + "includeRevisions, skipEmpty; part comments, headers, footers, notes, related. HTML: as Word, or "
        + "its tables by ranges. format: table (default), detailed, compact (workbooks). Paged.")]
    public Task<CallToolResult> Read(string path,
        [ReadParts] string part = "body",
        RangeSelection[]? ranges = null, string? sheet = null, [RangeFormats] string format = "table", bool skipBlanks = false,
        [Description("Workbook cells: cut longer texts, to save tokens.")] int? maxTextChars = null,
        [PageBytes, Description("Default 20000 for ranges; else 40000, soft.")] int? maxPageBytes = null,
        int startBlock = 1, int count = 100, bool includeRuns = false, bool includeRevisions = false, bool skipEmpty = false,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        bool sheets = false;
        return RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var kind = ViewOf(path, ranges is not null || sheet is not null);
            string target = Target(kind, path);
            CheckCsv(path, target, csv);
            if (sheets = kind == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherType(path), ("startBlock", startBlock != 1), ("count", count != 100), ("includeRuns", includeRuns),
                    ("includeRevisions", includeRevisions), ("skipEmpty", skipEmpty));
                if (part != "body" && IsHtml(path))
                    throw new InputException($"part={part} does not apply to {target}.", ReadFormats.HtmlAction);
                if (part == "comments")
                {
                    if (ReadFormats.IsDelimited(path))
                        throw new InputException($"part=comments does not apply to {target}: a CSV file has no comments.", "Read its cells with ranges.");
                    ReadFormats.Refuse(target + " with part=comments", "Omit range arguments when reading comments; name the worksheet with sheet.",
                        ("maxTextChars", maxTextChars is not null), ("ranges", ranges is not null), ("format", format != "table"), ("skipBlanks", skipBlanks));
                    return () => ReadComments(path, sheet, pageSize, continuation, expectedRevision, cancellationToken, maxPageBytes);
                }
                if (part != "body")
                    throw new InputException($"part={part} does not apply to {target}.", "Workbooks have part=body (ranges) and part=comments.");
                if (sheet is not null) ranges = WithDefaultSheet(ranges, sheet);
                if (ranges is null)
                    throw new InputException("ranges is required to read a workbook: 1-8 {sheet, range} selections.", "Locate data with inspect, find_rows or search, then pass its ranges.");
                WorkbookReader.ValidateTextLimit(maxTextChars, format);
                return () => ReadRanges(path, ranges, pageSize, continuation, expectedRevision, cancellationToken, format, skipBlanks, maxPageBytes ?? 20000, csv, maxTextChars);
            }
            ReadFormats.Refuse(target, OtherType(path), ("ranges", ranges is not null), ("sheet", sheet is not null), ("skipBlanks", skipBlanks), ("maxTextChars", maxTextChars is not null));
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
        }, () => sheets);
    }

    [McpServerTool(Name = "search", Title = "Search workbook or document text",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Find text anywhere. Workbook: stored values and formula caches of all/given sheets; per-sheet "
        + "counts, then cell locators with row context (headerRow, contextCells). Word: paragraph text "
        + "with locators and context, match contains or containsCaseInsensitive; scope=all adds headers, "
        + "footers, notes and comments. HTML: as Word, or its tables with sheets.")]
    public Task<CallToolResult> Search(string path, string query,
        [ValueModes] string match = "containsCaseInsensitive",
        [Description("Default 200 for workbooks, 60 for Word.")] int? contextChars = null,
        [Description("Default 500 for workbooks, 100 for Word.")] int? maxMatches = null,
        string[]? sheets = null, int? headerRow = null, int contextCells = 8,
        [WordScopes] string scope = "body",
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        bool inSheets = false;
        return RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            var format = ViewOf(path, sheets is not null || headerRow is not null || contextCells != 8);
            string target = Target(format, path);
            CheckCsv(path, target, csv);
            if (inSheets = format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherType(path), ("scope", scope != "body"));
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
        }, () => inSheets);
    }

    [McpServerTool(Name = "compare", Title = "Compare workbooks or documents",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Compare two files of one type; returns paged differences. Workbook: equally sized ranges left "
        + "and right by mode value, raw (stored values, types, formats) or formula; or mode=rows (left older): "
        + "rows added, removed or changed in whole sheets, matched by keyHeader or contents. Word: blocks by "
        + "position from leftStartBlock/rightStartBlock.")]
    public Task<CallToolResult> Compare(string leftPath, string rightPath,
        RangeSelection? left = null, RangeSelection? right = null, [AllowedValues("value", "raw", "formula", "rows")] string mode = "value",
        [Description("mode=rows: worksheets, default all.")] string[]? sheets = null, [Description("mode=rows: header of a column that identifies rows.")] string? keyHeader = null, int? headerRow = null,
        int leftStartBlock = 1, int rightStartBlock = 1, int count = 100,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null,
        CsvOptions? csv = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        bool inSheets = false;
        return RouteAsync(progress, cancellationToken, [(leftPath, expectedLeftRevision), (rightPath, expectedRightRevision)], () =>
        {
            bool byRows = mode == "rows", ranged = byRows || left is not null || right is not null;
            if (!byRows)
                ReadFormats.Refuse("mode=" + mode, "Pass mode=rows to compare worksheets by rows.", ("sheets", sheets is not null), ("keyHeader", keyHeader is not null), ("headerRow", headerRow is not null));
            var format = ViewOf(leftPath, ranged);
            var other = ViewOf(rightPath, ranged);
            if (format != other)
                throw new InputException($"compare needs two files of the same type, not {ReadFormats.Describe(format, leftPath)} and {ReadFormats.Describe(other, rightPath)}.", IsHtml(leftPath) || IsHtml(rightPath)
                    ? "Compare two workbooks or two Word documents. With left and right ranges, the tables of an HTML file are sheets table1, table2, ... and compare with a workbook."
                    : "Compare two workbooks or two Word documents.");
            string target = Target(format, leftPath);
            // A workbook, a CSV file and the tables of an HTML file may be compared; csv applies to
            // the side(s) that are CSV.
            CheckCsv(ReadFormats.IsDelimited(leftPath) ? leftPath : rightPath, ReadFormats.IsDelimited(leftPath) ? target : ReadFormats.Describe(other, rightPath), csv);
            if (inSheets = format == ReadFormat.Workbook)
            {
                ReadFormats.Refuse(target, OtherTypeAction, ("leftStartBlock", leftStartBlock != 1), ("rightStartBlock", rightStartBlock != 1), ("count", count != 100));
                if (byRows)
                {
                    ReadFormats.Refuse(target + " with mode=rows", "Omit left and right; mode=rows compares whole worksheets, chosen with sheets.", ("left", left is not null), ("right", right is not null));
                    RowCompare.Validate(sheets, keyHeader, headerRow);
                    return () => CompareRows(leftPath, rightPath, sheets, keyHeader, headerRow, pageSize, continuation, expectedLeftRevision, expectedRightRevision, cancellationToken, csv);
                }
                if (left is null || right is null)
                    throw new InputException("left and right are required to compare workbooks: one {sheet, range} each, of the same size.");
                return () => CompareRanges(leftPath, left, rightPath, right, mode, pageSize, continuation, expectedLeftRevision, expectedRightRevision, cancellationToken, csv);
            }
            ReadFormats.Refuse(target, IsHtml(leftPath) || IsHtml(rightPath) ? ReadFormats.HtmlAction : OtherTypeAction,
                ("left", left is not null), ("right", right is not null), ("mode", mode != "value"));
            return () => CompareWord(leftPath, rightPath, leftStartBlock, rightStartBlock, count, pageSize, continuation, expectedLeftRevision, expectedRightRevision, cancellationToken);
        }, () => inSheets);
    }
}
