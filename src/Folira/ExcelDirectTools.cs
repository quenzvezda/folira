using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Direct (OpenXML, no Office) Excel reading extensions; the existing tool methods route here.
public partial class Tools
{
    // The original exact find_rows path stays byte-for-byte unchanged unless a caller opts in.
    static bool IsExactLookup(string headerMatch, string keyMatch, ColumnFilter[]? filters)
        => headerMatch == "exact" && keyMatch == "exact" && (filters is null || filters.Length == 0);

    static string[] LookupLimitations(string headerMatch, string keyMatch, ColumnFilter[]? filters)
        => IsExactLookup(headerMatch, keyMatch, filters)
            ? []
            : ["Opt-in loose matching compares decoded stored/cache strings only; whitespace/case rules are stated per sheet in matching; colliding loose headers are reported as ambiguous_header"];

    static string[] InspectLimitations(string detail)
        => detail == "structures"
            ? ["Structure listings cover defined names, tables, merged areas and worksheet/x14 data validations as stored; rules, names and table formulas are not evaluated; conditional formats, drawings and other structures are flagged only"]
            : [];

    [McpServerTool(Name = "search_values", Title = "Search workbook values",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Search stored values and formula caches of all or selected XLSX worksheets for a string when you "
        + "do not know the headers. Default match is containsCaseInsensitive; dates are also compared by "
        + "their interpretation. Returns complete per-sheet counts, then matches with cell locators and row "
        + "context. Formula text and displayed text are not searched.")]
    public CallToolResult SearchValues(string path, string query, string[]? sheets = null, [ValueModes] string match = "containsCaseInsensitive", int? headerRow = null, int contextCells = 8, int contextChars = 200, int maxMatches = 500, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default)
    {
        return ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "search-values",
            query,
            sheets,
            match,
            headerRow,
            contextCells,
            contextChars,
            maxMatches
        },
        [
            "Stored values and formula caches only; formulas are not recalculated and cached/external values may be stale",
            "Displayed text, number formatting beyond supported date/time interpretations, and formula text are not searched",
            "Omitted sheets search every supported worksheet; chart/dialog/macro sheets are not read",
            "Each sheet is scanned once (a second scan only when listed matches would buffer more than 8 million characters); full-sheet scans capped at 2 million stored cells per sheet"
        ], cancellationToken, p => WorkbookItems(p, w => w.SearchValues(sheets, query, match, headerRow, contextCells, contextChars, maxMatches, cancellationToken)), metadata: _ => new
        {
            searchScope = WorkbookReader.ValueSearchScope,
            match,
            cellFields = "cell uses the compact read_ranges fields; rowContext.cells carry Address/ValueType/Value/Interpretation/FormulaType and header when headerRow is given",
            contextTruncation = "ValueTruncated=true with ValueLength marks a context value shortened to contextChars; rowContext.truncated marks omitted populated cells",
            matchTruncation = "summary.listed < summary.matchCount with reason max_matches marks matches not listed",
            replaceableCount = "summary.replaceableCount counts the matches replace_values would change with the same match mode: stored text constants matched on their value (not numbers, dates, interpretations or formula caches)"
        });
    }
}
