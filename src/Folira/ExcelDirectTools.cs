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

    // The workbook branch of the search tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult SearchValues(string path, string query, string[]? sheets = null, [ValueModes] string match = "containsCaseInsensitive", int? headerRow = null, int contextCells = 8, int contextChars = 200, int maxMatches = 500, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, CsvOptions? csv = null)
    {
        return ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "search-values",
            query,
            sheets,
            match,
            headerRow,
            contextCells,
            contextChars,
            maxMatches,
            csv
        }, cancellationToken, p => WorkbookItems(p, csv, cancellationToken, w => w.SearchValues(sheets, query, match, headerRow, contextCells, contextChars, maxMatches, cancellationToken)),
            metadata: p => DelimitedText.NulMetadata(p, csv, cancellationToken), sheets: true);
    }
}
