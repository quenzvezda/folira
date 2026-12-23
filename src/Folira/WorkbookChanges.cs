using System.ComponentModel;
using ModelContextProtocol;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Comparing workbooks by rows: compare mode=rows for two files (RowCompare.cs) and
// workbook_changes for one file and an earlier version from the history (WorkbookHistory.cs).
public partial class Tools
{
    // Earlier workbook versions; null when this server keeps none (serve sets it).
    internal WorkbookHistory? History { get; set; }

    // Whether WorkbookReader read this source: a workbook, a CSV file or the tables of an HTML file.
    static bool ReadAsWorkbook(SourceLease source)
        => HtmlSheets.Is(source.ContentPath) || source.ContentFormat == "xlsx" || Path.GetExtension(source.ContentPath).ToLowerInvariant() is ".xlsx" or ".xlsm" or ".csv" or ".tsv";

    static WorkbookVersion VersionOf(string contentPath, CsvOptions? csv, string[]? sheets, CancellationToken ct)
    {
        using var workbook = new WorkbookReader(contentPath, DelimitedText.Is(contentPath) ? csv : null, ct);
        return workbook.Version(ct, sheets);
    }

    // Called while the source is held, so the version stored is the one of its revision.
    void Remember(SourceLease source, CancellationToken ct)
    {
        if (History is { } history && ReadAsWorkbook(source))
            history.Remember(source.Path, source.Revision, () => VersionOf(source.ContentPath, null, null, ct));
    }

    // The rows branch of the compare tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult CompareRows(string leftPath, string rightPath, string[]? sheets = null, string? keyHeader = null, int? headerRow = null, [PageSize] int pageSize = 100, string? continuation = null, string? expectedLeftRevision = null, string? expectedRightRevision = null, CancellationToken cancellationToken = default, CsvOptions? csv = null)
        => ComparePage(leftPath, rightPath, expectedLeftRevision, expectedRightRevision, pageSize, continuation, new
        {
            operation = "compare-rows",
            sheets,
            keyHeader,
            headerRow,
            csv
        }, cancellationToken, (a, b) => RowCompare.Compare(VersionOf(a, csv, sheets, cancellationToken), VersionOf(b, csv, sheets, cancellationToken), sheets, keyHeader, headerRow, cancellationToken), (a, b) => CompareNulMetadata(a, b, csv, cancellationToken), sheets: true);

    const int ListedVersions = 10;

    static FoliraException HistoryOff() => new("history_off",
        "The history of workbook versions is off, so there is no earlier version to compare with. Only the user turns it on, because it keeps workbook contents on this computer.",
        "To see changes from now on, the user can run: \"" + Path.Combine(AppContext.BaseDirectory, "folira.exe") + "\" history on. Two files, such as two downloads, compare without it: compare with mode=rows.");

    [McpServerTool(Name = "workbook_changes", Title = "Show workbook changes since an earlier read",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("What changed in a workbook since an earlier version Folira read, for example before the user overwrote "
        + "it: rows added, removed or changed with old and new values, fills and hidden state, as compare mode=rows. "
        + "since: a date or a revision from versions; default the last different version. Needs the history, which "
        + "the user turns on.")]
    public Task<CallToolResult> WorkbookChanges(string path, string? since = null, string[]? sheets = null, string? keyHeader = null, int? headerRow = null,
        [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
        => RouteAsync(progress, cancellationToken, [(path, expectedRevision)], () =>
        {
            WorkbookOnly(path, "workbook_changes", "Use compare for two versions of a Word document.");
            RowCompare.Validate(sheets, keyHeader, headerRow);
            if (History is not { Enabled: true }) throw HistoryOff();
            return () => Guard(() => WithSource(path, expectedRevision, cancellationToken, source =>
            {
                Remember(source, cancellationToken);
                var versions = History.Versions(source.Path);
                var result = new Dictionary<string, object?> { ["source"] = SourceOf(source) };
                var earlier = WorkbookHistory.Choose(versions, source.Revision, since);
                if (earlier is null)
                    result["note"] = "No earlier version of this file is stored. This version is kept from now on; ask again after the file changed.";
                else
                {
                    result["comparedWith"] = Described(earlier);
                    result["result"] = pagination.Page(RowCompare.Compare(History.Load(earlier), VersionOf(source.ContentPath, null, null, cancellationToken), sheets, keyHeader, headerRow, cancellationToken), new
                    {
                        operation = "workbook-changes",
                        path = source.Path.ToUpperInvariant(),
                        earlier = earlier.Revision,
                        sheets,
                        keyHeader,
                        headerRow
                    }, source.Revision, pageSize, continuation, cancellationToken, softPageBytes: PageLimits.SoftPageBytes, bindItems: source.ConvertedFrom is not null);
                }
                result["versions"] = versions.Where(v => v.Revision != source.Revision).Reverse().Take(ListedVersions).Select(Described).ToArray();
                return result;
            }, sheets: true));
        }, () => true);

    static object Described(HistoryEntry version) => new { revision = version.Revision, firstRead = WorkbookHistory.Local(version.ReadUtc), lastRead = WorkbookHistory.Local(version.LastReadUtc) };
}
