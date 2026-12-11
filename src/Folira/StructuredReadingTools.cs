using System.ComponentModel;
using System.ComponentModel.DataAnnotations;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

public partial class Tools
{
    [McpServerTool(Name = "inspect_workbook", Title = "Inspect workbook structure",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("List worksheets with visibility and the bounding box of stored cells (not Excel's UsedRange). "
        + "Start here with an unfamiliar workbook. detail=structures adds defined names, tables, merged "
        + "areas and data validations per sheet, capped by maxStructureItems with complete counts. Direct "
        + "read; Office is not started.")]
    public CallToolResult InspectWorkbook(string path, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default, [AllowedValues("summary", "structures")] string detail = "summary", int maxStructureItems = 200)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "inspect",
            detail,
            maxStructureItems
        }, ["Stored-cell area is not visual extent or native Excel UsedRange", "No calculation, formatting/display or embedded object interpretation", .. InspectLimitations(detail)], cancellationToken, p => WorkbookItems(p, w => w.InspectDetail(detail, maxStructureItems, cancellationToken)));
    [McpServerTool(Name = "find_rows", Title = "Find workbook rows by key",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Find rows by key across 1-16 XLSX sheets, returning selected header-named columns; header "
        + "rows may differ per sheet. Use it when you know the key column, search_values when you do not. "
        + "Matching is exact on stored values; keyType=date, headerMatch, keyMatch and filters loosen it. "
        + "Missing or ambiguous headers and duplicate keys are reported, never guessed.")]
    public CallToolResult FindRows(string path, string[] sheets, string keyHeader, string key, string[] columns, int? headerRow = null, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default,
        [AllowedValues("stored", "date")] string keyType = "stored",
        [OutputFormats] string format = "compact",
        [HeaderModes] string headerMatch = "exact",
        [ValueModes] string keyMatch = "exact",
        ColumnFilter[]? filters = null)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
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
            filters
        }, ["Header detection searches physical rows 1..50 only; use headerRow for later headers", keyType == "date" ? "Calendar day from supported stored/cache dates; timezone-free ISO date/date-time only; unformatted numbers, text, time-only, durations, unsupported formats and fictional1900-02-29 excluded; formula cache freshness unknown" : "Exact ordinal decoded stored/cache values; formulas not calculated; header and duplicate ambiguity explicitly reported", "Full-sheet scans capped at 2 million stored cells per sheet", .. LookupLimitations(headerMatch, keyMatch, filters)], cancellationToken, p => WorkbookItems(p, w => IsExactLookup(headerMatch, keyMatch, filters) ? w.Find(sheets, keyHeader, key, columns, headerRow, cancellationToken, keyType, format) : w.FindMatching(sheets, keyHeader, key, columns, headerRow, cancellationToken, keyType, format, headerMatch, keyMatch, filters)), metadata: _ => new
        {
            format,
            compactDefaults = format == "compact" ? new
            {
                Value = "Omitted when no stored value or formula cache exists. FormulaType indicates a stored formula. Shared followers carry DerivedFormula (translated from the master, not stored text) only when translation is certain; DerivedFormulaStatus explains a follower left unexpanded.",
                RawValue = "Same as Value when omitted. RawValueAbsent=true indicates no raw value element.",
                NumberFormat = "General when omitted. NumberFormatAbsent=true indicates no available format.",
                InterpretationStatus = "For an uninterpreted number with omitted status: numeric; display formatting not applied."
            } : null
        });
    [McpServerTool(Name = "read_comments", Title = "Read workbook comments",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Read one XLSX sheet's legacy notes and threaded comment conversations (root, then replies) with "
        + "cell locators, resolved author names, stored timestamps and resolved state. Excel's placeholder "
        + "note for a thread is not reported twice; unreadable threaded parts are reported as unsupported.")]
    public CallToolResult ReadComments(string path, string sheet, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "comments",
            sheet
        }, ["Legacy note text/author only; rich styling and VML appearance omitted", "Threaded comments: plain text, stored dT timestamps without asserted timezone, mentions not resolved; a legacy note naming a reported thread (author tc={id} or xr:uid) on the same cell is treated as Excel's placeholder and omitted"], cancellationToken, p => WorkbookItems(p, w => w.Comments(sheet, cancellationToken)));
    static IEnumerable<object> WorkbookItems(string path, Func<WorkbookReader, IEnumerable<object>> read)
    {
        using var w = new WorkbookReader(path);
        foreach (var item in read(w))
            yield return item;
    }
    [McpServerTool(Name = "read_word", Title = "Read Word document",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Read DOCX main-body blocks: headings (outline level, style chain), paragraphs, tables, image metadata, unsupported markers. startBlock/count (1..1000); locators are revision-scoped. includeRuns adds inline runs; includeRevisions, tracked changes (author/date, accepted/original text); skipEmpty omits empty paragraphs. Other parts: read_word_parts.")]
    public CallToolResult ReadWord(string path, int startBlock = 1, int count = 100, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default, bool includeRuns = false, bool includeRevisions = false, bool skipEmpty = false)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "word",
            startBlock,
            count,
            includeRuns,
            includeRevisions,
            skipEmpty
        }, ["Main-body XML extraction is not a complete visual representation; headers/footers/footnotes/endnotes/comments are read separately with read_word_parts", "Deleted revision text omitted and revision markers reported; fields not evaluated; numbering not resolved", "Heading outline resolves direct paragraph properties, then the paragraph (or default) style and its basedOn chain; cyclic or deeper-than-16 chains are marked in unsupported and not treated as headings", includeRuns ? "Runs carry direct bold/italic/underline and external hyperlinks only; style-inherited formatting is not resolved. A run listing otherFormatting (e.g. color, sz, rStyle) loses those properties if its paragraph is replaced" : "Inline formatting omitted; use includeRuns=true before replacing formatted paragraphs", "Drawings expose original embedded image metadata; external targets never fetched; tables remain structural", .. (skipEmpty ? ["skipEmpty omits top-level paragraphs with no text other than spaces/tabs and no image, field, revision or heading; block numbers and locators are unchanged, so a gap in locators marks omitted blocks; paragraphs inside table cells are kept"] : Array.Empty<string>()), .. (includeRevisions ? ["Paragraphs with tracked changes add revisions (locator, type, author, date, text, offset) plus acceptedText (all changes accepted) and originalText (all rejected); text keeps its default view (deletions omitted); table row/cell structure revisions are not listed"] : Array.Empty<string>())], cancellationToken, p => WordItems(p, startBlock, count, cancellationToken, includeRuns, includeRevisions, skipEmpty));
    static IEnumerable<object> WordItems(string path, int start, int count, CancellationToken ct, bool includeRuns = false, bool includeRevisions = false, bool skipEmpty = false)
    {
        using var w = new WordReader(path) { IncludeRuns = includeRuns, IncludeRevisions = includeRevisions };
        foreach (var item in w.Blocks(start, count, ct, skipEmpty))
            yield return item;
    }
    [McpServerTool(Name = "read_word_image", Title = "Extract Word image",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Extract a supported original embedded PNG/JPEG used by a main-body DOCX drawing, max 8 MB. Required expectedRevision binds the relationship id from read_word to the same document. Returns inline original image; no external fetch, temp file, image decoding or page-layout rendering.")]
    public CallToolResult ReadWordImage(string path, string relationshipId, string expectedRevision, string? sessionId = null, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            if (string.IsNullOrWhiteSpace(expectedRevision))
                throw new InputException("expectedRevision is required with an image locator; pass the revision returned by read_word.");
            return sessions.Use(path, expectedRevision, sessionId, cancellationToken, (source, expires) =>
            {
                using var word = new WordReader(source.ContentPath);
                var image = word.ExtractImage(relationshipId);
                return Contract.Result(id, new
                {
                    source = new
                    {
                        path = source.Path,
                        revision = source.Revision,
                        location = "word/document.xml#relationship:" + relationshipId
                    },
                    image = new
                    {
                        part = image.Part,
                        mimeType = image.Mime,
                        bytes = image.Bytes.Length,
                        semantics = "original embedded image; not rendered containing page; image decoding/dimensions not validated"
                    },
                    readSession = new
                    {
                        sessionId,
                        expiresUtc = expires
                    }
                }, image: ImageContentBlock.FromBytes(image.Bytes, image.Mime));
            });
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "compare_ranges", Title = "Compare workbook ranges",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Compare two equally sized XLSX rectangles cell by cell, in one or two workbooks. mode value "
        + "(default) compares decoded values and dates, raw compares stored values, types and formats, "
        + "formula compares effective formulas (derived for shared-formula followers). Returns paged "
        + "differences and both revisions; never recalculates or compares appearance.")]
    public CallToolResult CompareRanges(string leftPath, RangeSelection left, string rightPath, RangeSelection right, [AllowedValues("value", "raw", "formula")] string mode = "value", [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null, CancellationToken cancellationToken = default)
        => ComparePage(leftPath, rightPath, expectedLeftRevision, expectedRightRevision, pageSize, continuation, new
        {
            operation = "compare-ranges",
            left,
            right,
            mode
        }, cancellationToken, (a, b) => CompareRangeItems(a, left, b, right, mode, cancellationToken));
    static IEnumerable<object> CompareRangeItems(string a, RangeSelection left, string b, RangeSelection right, string mode, CancellationToken ct)
    {
        using var l = new WorkbookReader(a);
        using var r = new WorkbookReader(b);
        foreach (var item in WorkbookReader.Compare(l, left, r, right, mode, ct))
            yield return item;
    }
    [McpServerTool(Name = "compare_word", Title = "Compare Word documents",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Compare two DOCX main-body block sequences by relative position: paragraph and heading text, "
        + "tables and embedded image hashes, ignoring locators and relationship ids. Returns paged "
        + "differences with both revisions. Appearance, fields and unsupported content are out of scope.")]
    public CallToolResult CompareWord(string leftPath, string rightPath, int leftStartBlock = 1, int rightStartBlock = 1, int count = 100, [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null, CancellationToken cancellationToken = default)
        => ComparePage(leftPath, rightPath, expectedLeftRevision, expectedRightRevision, pageSize, continuation, new
        {
            operation = "compare-word",
            leftStartBlock,
            rightStartBlock,
            count
        }, cancellationToken, (a, b) => CompareWordItems(a, b, leftStartBlock, rightStartBlock, count, cancellationToken));
    CallToolResult ComparePage(string a, string b, string? ar, string? br, int pageSize, string? continuation, object query, CancellationToken ct, Func<string, string, IEnumerable<object>> read)
        => Guard(() =>
        {
            ct.ThrowIfCancellationRequested();
            using var l = policy.OpenSource(a, ar);
            using var r = policy.OpenSource(b, br);
            object page = pagination.Page(read(l.ContentPath, r.ContentPath), new
            {
                leftPath = l.Path.ToUpperInvariant(),
                rightPath = r.Path.ToUpperInvariant(),
                query
            }, l.Revision + ":" + r.Revision, pageSize, continuation, ["Selected stored/extracted content differences only; not visual equivalence or a full document comparison", "Cached values not recalculated; unsupported extraction contents may differ without a supported difference"], ct);
            l.Verify();
            r.Verify();
            ct.ThrowIfCancellationRequested();
            return new
            {
                leftSource = new
                {
                    path = l.Path,
                    revision = l.Revision
                },
                rightSource = new
                {
                    path = r.Path,
                    revision = r.Revision
                },
                comparison = "selected_extracted_content_only",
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
        using var l = new WordReader(a);
        using var r = new WordReader(b);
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
