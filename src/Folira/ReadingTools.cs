using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

public partial class Tools
{
    readonly ReadPagination pagination = new();
    readonly LegacyConversions conversions = new(policy);
    internal LegacyConversions Conversions => conversions;
    public void Dispose() { lock (writeGate) { if (toolsDisposed) return; toolsDisposed = true; writeService?.Dispose(); } renders.Dispose(); nativeExcel.Dispose(); conversions.Dispose(); CsvScans.Clear(); }
    static CallToolResult Guard(Func<object> action)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            return Contract.Result(id, action());
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    // Every direct read holds the saved source for one call only: SHA256 before reading and
    // again afterwards, so a result never mixes two revisions.
    T WithSource<T>(string path, string? expectedRevision, CancellationToken ct, Func<SourceLease, T> action, bool sheets = false)
    {
        path = policy.Authorize(path);
        ct.ThrowIfCancellationRequested();
        using var lease = OpenRead(path, expectedRevision, sheets);
        T result = action(lease);
        lease.Verify();
        ct.ThrowIfCancellationRequested();
        return result;
    }
    // A read source: the original file, pointed at its converted snapshot for .xls/.xlsb/.doc and
    // HTML (sheets: the workbook branch of a tool, which reads the tables of an HTML file).
    SourceLease OpenRead(string path, string? expectedRevision, bool sheets = false)
    {
        var lease = policy.OpenReadSource(path, expectedRevision);
        try { conversions.Attach(lease, sheets); return lease; }
        catch { lease.Dispose(); throw; }
    }
    // The source as responses report it: the revision to pass back as expectedRevision, the
    // open-elsewhere note only when a private copy of the last saved version was read, the
    // original extension of a converted file, the content format of a file whose bytes differ
    // from its extension (HTML, or OpenXML under a legacy name), and (inspect only) the tables of
    // an HTML document that can be read as sheets, and whether macros are present.
    internal static Dictionary<string, object?> SourceOf(SourceLease source, bool inspect = false)
    {
        var result = new Dictionary<string, object?> { ["revision"] = source.Revision };
        if (source.OpenElsewhere) result["openElsewhere"] = SourceLease.OpenElsewhereNote;
        if (source.ConvertedFrom is not null) result["convertedFrom"] = source.ConvertedFrom;
        if (source.ContentFormat is not null) result["contentFormat"] = source.ContentFormat;
        if (inspect && source.HtmlTables is { Count: > 0 } tables)
        {
            result["tables"] = tables.Take(MaxListedTables).Select(t => new { sheet = t.Name, area = t.Area }).ToArray();
            if (tables.Count > MaxListedTables) result["tableCount"] = tables.Count;
        }
        if (inspect && (source.ConvertedFrom is not null ? source.ConvertedMacros
            : (ReadFormats.IsMacroEnabled(source.Path) || source.ContentFormat is "docx" or "xlsx") && LegacyContainer.PackageMacros(source.ContentPath)))
            result["macros"] = MacrosNote;
        return result;
    }
    internal const int MaxListedTables = 50;
    internal const string MacrosNote = "present; never read or run";
    // Pages are bounded softly by softPageBytes (PageLimits.SoftPageBytes unless the caller
    // chose another budget): a page ends before the item that would cross it, but its first item
    // may use up to the hard maxPageBytes. Workbook ranges pass softPageBytes null and keep
    // their strict maxPageBytes.
    CallToolResult ReadPage(string path, string? expectedRevision, string? continuation, int pageSize, object query, CancellationToken ct, Func<string, IEnumerable<object>> read, int maxPageBytes = PageLimits.MaxPageBytes, Func<string, object?>? metadata = null, int? softPageBytes = PageLimits.SoftPageBytes, bool inspect = false, bool sheets = false)
        => Guard(() => WithSource(path, expectedRevision, ct, source =>
        {
            var page = pagination.Page(read(source.ContentPath), new
            {
                path = source.Path.ToUpperInvariant(),
                query
            }, source.Revision, pageSize, continuation, ct, maxPageBytes, metadata?.Invoke(source.ContentPath), softPageBytes, bindItems: source.ConvertedFrom is not null);
            Remember(source, ct);
            return new { source = SourceOf(source, inspect), result = page };
        }, sheets));
    // The workbook branch of the read tool (ReadTools.cs); not an MCP tool itself.
    public CallToolResult ReadRanges(string path, RangeSelection[] ranges, [PageSize] int pageSize = 100, string? continuation = null, string? expectedRevision = null, CancellationToken cancellationToken = default, [RangeFormats] string format = "table", bool skipBlanks = false, [PageBytes] int maxPageBytes = 20000, CsvOptions? csv = null, int? maxTextChars = null)
        => ReadPage(path, expectedRevision, continuation, pageSize, new
        {
            operation = "ranges",
            ranges,
            format,
            skipBlanks,
            maxTextChars,
            csv
        }, cancellationToken, p => RangeItems(p, ranges, format, skipBlanks, csv, cancellationToken, maxTextChars), maxPageBytes, p => RangeMetadata(p, ranges, format, skipBlanks, csv, cancellationToken), softPageBytes: null, sheets: true);
    static IEnumerable<object> RangeItems(string path, RangeSelection[] ranges, string format, bool skipBlanks, CsvOptions? csv, CancellationToken ct, int? maxTextChars)
    {
        using var workbook = new WorkbookReader(path, csv, ct);
        foreach (var item in workbook.Ranges(ranges, ct, format, skipBlanks, maxTextChars))
            yield return item;
    }
    static object RangeMetadata(string path, RangeSelection[] ranges, string format, bool skipBlanks, CsvOptions? csv, CancellationToken ct)
    {
        using var workbook = new WorkbookReader(path, csv, ct);
        return workbook.RangeMetadata(ranges, format, skipBlanks, ct);
    }
}
