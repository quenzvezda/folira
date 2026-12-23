using System.ComponentModel;
using ModelContextProtocol;
using System.ComponentModel.DataAnnotations;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

public partial class Tools
{
    // The workbook branch of the inspect tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult InspectWorkbook(string path, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, [AllowedValues("summary", "structures")] string detail = "summary", int maxStructureItems = 200, CsvOptions? csv = null)
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "inspect",
            detail,
            maxStructureItems,
            csv
        }, cancellationToken, p => WorkbookItems(p, csv, cancellationToken, w => w.InspectDetail(detail, maxStructureItems, cancellationToken)), inspect: true, sheets: true);
    [McpServerTool(Name = "find_rows", Title = "Find workbook rows by key",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [McpMeta("anthropic/alwaysLoad", true)]
    [Description("Find workbook rows by key across 1-16 sheets, returning named header columns; header rows may "
        + "differ per sheet. Use it when you know the key column, else search. Exact on stored values; "
        + "keyType=date, headerMatch, keyMatch loosen it; filters (also gt, gte, lt, lte for numbers and "
        + "ISO dates) narrow it. key null: any row. Counts and sums: use summarize.")]
    public Task<CallToolResult> FindRows(string path, string[] sheets, string keyHeader, string? key, string[] columns, int? headerRow = null, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default,
        [AllowedValues("stored", "date")] string keyType = "stored",
        [RangeFormats] string format = "table",
        [HeaderModes] string headerMatch = "exact",
        [ValueModes] string keyMatch = "exact",
        ColumnFilter[]? filters = null,
        [Description("Rows with a cell of this RGB fill in any column, e.g. FFFF00.")] string? fillColor = null,
        [Description("Leave out rows hidden by a filter or by hand.")] bool visibleOnly = false,
        [Description("Cut longer texts, to save tokens.")] int? maxTextChars = null,
        CsvOptions? csv = null,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            WorkbookOnly(path, "find_rows", "Use search to find text in a Word document.");
            WorkbookReader.ValidateTextLimit(maxTextChars, format);
            string target = IsHtml(path) ? ReadFormats.HtmlTables(path) : ReadFormats.Describe(ReadFormat.Workbook, path);
            CheckCsv(path, target, csv);
            if (ReadFormats.IsDelimited(path) || IsHtml(path))
            {
                ReadFormats.Refuse(target + ": its values are text, never dates", "Match the stored text with keyType=stored.", ("keyType=date", keyType == "date"));
                ReadFormats.Refuse(target + ": its rows have no fills and are never hidden", "Omit fillColor and visibleOnly; filter on values with filters.", ("fillColor", fillColor is not null), ("visibleOnly", visibleOnly));
            }
            return () => ReadPage(path, expectedRevision, continuation, pageSize, new
            {
                operation = "find",
                sheets,
                keyHeader,
                key,
                columns,
                headerRow,
                keyType,
                format,
                headerMatch,
                keyMatch,
                filters,
                fillColor,
                visibleOnly,
                maxTextChars,
                csv
            }, cancellationToken, p => WorkbookItems(p, csv, cancellationToken, w => key is not null && fillColor is null && !visibleOnly && IsExactLookup(headerMatch, keyMatch, filters) ? w.Find(sheets, keyHeader, key, columns, headerRow, cancellationToken, keyType, format, maxTextChars) : w.FindMatching(sheets, keyHeader, key, columns, headerRow, cancellationToken, keyType, format, headerMatch, keyMatch, filters, fillColor, visibleOnly, maxTextChars)),
                metadata: p => DelimitedText.NulMetadata(p, csv, cancellationToken), sheets: true);
        }, () => true);
    // The workbook branch of the read tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult ReadComments(string path, string? sheet, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, int? maxPageBytes = null)
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "comments",
            sheet
        }, cancellationToken, p => WorkbookItems(p, null, cancellationToken, w => w.Comments(w.SheetOrOnly(sheet), cancellationToken)), softPageBytes: maxPageBytes ?? PageLimits.SoftPageBytes);
    static IEnumerable<object> WorkbookItems(string path, CsvOptions? csv, CancellationToken ct, Func<WorkbookReader, IEnumerable<object>> read)
    {
        using var w = new WorkbookReader(path, csv, ct);
        foreach (var item in read(w))
            yield return item;
    }
    // The Word branch of the read tool (ReadTools.cs); not an MCP tool itself.
    // format: table (lean, the default) or detailed (every locator and default field).
    public CallToolResult ReadWord(string path, int startBlock = 1, int count = 100, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, bool includeRuns = false, bool includeRevisions = false, bool skipEmpty = false, int? maxPageBytes = null, string format = "table")
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "word",
            startBlock,
            count,
            includeRuns,
            includeRevisions,
            skipEmpty,
            format
        }, cancellationToken, p => WordItems(p, startBlock, count, cancellationToken, includeRuns, includeRevisions, skipEmpty, format), softPageBytes: maxPageBytes ?? PageLimits.SoftPageBytes);
    // Word read formats: table (lean) or detailed; compact is a workbook format.
    internal static bool LeanWord(string format)
        => format is "table" or "detailed" ? format == "table" : throw new InputException("format must be table or detailed for a Word document.", "Use format table (default, lean) or detailed.");
    static IEnumerable<object> WordItems(string path, int start, int count, CancellationToken ct, bool includeRuns, bool includeRevisions, bool skipEmpty, string format)
    {
        using var w = new WordReader(path) { IncludeRuns = includeRuns, IncludeRevisions = includeRevisions, Lean = LeanWord(format) };
        foreach (var item in w.Blocks(start, count, ct, skipEmpty))
            yield return item;
    }
    [McpServerTool(Name = "read_word_image", Title = "Extract Word image",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Extract a supported original embedded PNG/JPEG used by a main-body Word drawing, max 8 MB. Required expectedRevision binds the relationship id from read to the same document. Returns inline original image; no external fetch, temp file, image decoding or page-layout rendering.")]
    public Task<CallToolResult> ReadWordImage(string path, string relationshipId, string expectedRevision, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            string id = Guid.NewGuid().ToString("N");
            if (string.IsNullOrWhiteSpace(expectedRevision))
                throw new InputException("expectedRevision is required with an image locator; pass the revision returned by read.");
            if (FormatOf(path) != ReadFormat.Word)
                throw new InputException($"read_word_image reads Word documents only, not {ReadFormats.Describe(ReadFormat.Workbook, path)}.");
            return () => WithSource(path, expectedRevision, cancellationToken, source =>
            {
                using var word = new WordReader(source.ContentPath);
                var image = word.ExtractImage(relationshipId);
                return Contract.Result(id, new
                {
                    source = SourceOf(source),
                    image = new
                    {
                        part = image.Part,
                        mimeType = image.Mime,
                        bytes = image.Bytes.Length
                    }
                }, image: ImageContentBlock.FromBytes(image.Bytes, image.Mime));
            });
        });
    [McpServerTool(Name = "read_workbook_image", Title = "Extract workbook image",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Original embedded PNG/JPEG (max 8 MB) of a workbook, inline. image is the image value of a cell in "
        + "read, or of an image item in inspect detail=structures, which also lists floating pictures; "
        + "expectedRevision is the revision returned with it. Nothing external is fetched.")]
    public Task<CallToolResult> ReadWorkbookImage(string path, string image, string expectedRevision, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            string id = Guid.NewGuid().ToString("N");
            if (string.IsNullOrWhiteSpace(expectedRevision))
                throw new InputException("expectedRevision is required with an image name; pass the revision returned by read or inspect.");
            WorkbookOnly(path, "read_workbook_image", "Use read_word_image for a Word document.");
            if (ReadFormats.IsDelimited(path) || IsHtml(path))
                throw new InputException("read_workbook_image reads Excel workbooks only; a CSV file has no images.", "Use read_word_image for the images of an HTML file.");
            return () => WithSource(path, expectedRevision, cancellationToken, source =>
            {
                using var workbook = new WorkbookReader(source.ContentPath, null, cancellationToken);
                var (bytes, mimeType) = workbook.ReadImage(image);
                return Contract.Result(id, new { source = SourceOf(source), image = new { part = image, mimeType, bytes = bytes.Length } }, image: ImageContentBlock.FromBytes(bytes, mimeType));
            });
        });
    // The workbook branch of the compare tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult CompareRanges(string leftPath, RangeSelection left, string rightPath, RangeSelection right, [AllowedValues("value", "raw", "formula")] string mode = "value", [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null, CancellationToken cancellationToken = default, CsvOptions? csv = null)
        => ComparePage(leftPath, rightPath, expectedLeftRevision, expectedRightRevision, pageSize, continuation, new
        {
            operation = "compare-ranges",
            left,
            right,
            mode,
            csv
        }, cancellationToken, (a, b) => CompareRangeItems(a, left, b, right, mode, csv, cancellationToken), (a, b) => CompareNulMetadata(a, b, csv, cancellationToken), sheets: true);
    // Dropped NUL characters are not differences, so the result says which side had them.
    static object? CompareNulMetadata(string a, string b, CsvOptions? csv, CancellationToken ct)
    {
        var sides = new Dictionary<string, object>();
        if (DelimitedText.NulMetadata(a, csv, ct) is { } left) sides["left"] = left;
        if (DelimitedText.NulMetadata(b, csv, ct) is { } right) sides["right"] = right;
        return sides.Count == 0 ? null : sides;
    }
    // csv applies to whichever side is a .csv/.tsv file.
    static IEnumerable<object> CompareRangeItems(string a, RangeSelection left, string b, RangeSelection right, string mode, CsvOptions? csv, CancellationToken ct)
    {
        using var l = new WorkbookReader(a, DelimitedText.Is(a) ? csv : null, ct);
        using var r = new WorkbookReader(b, DelimitedText.Is(b) ? csv : null, ct);
        foreach (var item in WorkbookReader.Compare(l, left, r, right, mode, ct))
            yield return item;
    }
    // The Word branch of the compare tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult CompareWord(string leftPath, string rightPath, int leftStartBlock = 1, int rightStartBlock = 1, int count = 100, [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null, CancellationToken cancellationToken = default)
        => ComparePage(leftPath, rightPath, expectedLeftRevision, expectedRightRevision, pageSize, continuation, new
        {
            operation = "compare-word",
            leftStartBlock,
            rightStartBlock,
            count
        }, cancellationToken, (a, b) => CompareWordItems(a, b, leftStartBlock, rightStartBlock, count, cancellationToken));
    CallToolResult ComparePage(string a, string b, string? ar, string? br, int pageSize, string? continuation, object query, CancellationToken ct, Func<string, string, IEnumerable<object>> read, Func<string, string, object?>? metadata = null, bool sheets = false)
        => Guard(() =>
        {
            ct.ThrowIfCancellationRequested();
            using var l = OpenRead(a, ar, sheets);
            using var r = OpenRead(b, br, sheets);
            var page = pagination.Page(read(l.ContentPath, r.ContentPath), new
            {
                leftPath = l.Path.ToUpperInvariant(),
                rightPath = r.Path.ToUpperInvariant(),
                query
            }, l.Revision + ":" + r.Revision, pageSize, continuation, ct, metadata: metadata?.Invoke(l.ContentPath, r.ContentPath), softPageBytes: PageLimits.SoftPageBytes, bindItems: l.ConvertedFrom is not null || r.ConvertedFrom is not null);
            Remember(l, ct);
            Remember(r, ct);
            l.Verify();
            r.Verify();
            ct.ThrowIfCancellationRequested();
            return new
            {
                leftSource = SourceOf(l),
                rightSource = SourceOf(r),
                result = page
            };
        });
    static string WordSignature(object block)
    {
        var node = JsonSerializer.SerializeToNode(block)!;
        void Clean(JsonNode? n)
        {
            if (n is JsonObject obj)
            {
                foreach (string key in new[] { "locator", "relationshipId", "part", "styleId" })
                    obj.Remove(key);
                foreach (var pair in obj.ToArray())
                    Clean(pair.Value);
            }
            else if (n is JsonArray array)
                foreach (var item in array)
                    Clean(item);
        }
        Clean(node);
        return node.ToJsonString();
    }
    static IEnumerable<object> CompareWordItems(string a, string b, int ast, int bst, int count, CancellationToken ct)
    {
        using var l = new WordReader(a) { OmitEmptyLists = true };
        using var r = new WordReader(b) { OmitEmptyLists = true };
        using var le = l.Blocks(ast, count, ct).GetEnumerator();
        using var re = r.Blocks(bst, count, ct).GetEnumerator();
        int offset = 0;
        while (true)
        {
            bool lm = le.MoveNext(), rm = re.MoveNext();
            if (!lm && !rm)
                yield break;
            offset++;
            if (!lm || !rm || WordSignature(le.Current) != WordSignature(re.Current))
                yield return new
                {
                    relativeBlock = offset,
                    left = lm ? le.Current : null,
                    right = rm ? re.Current : null
                };
        }
    }
}
