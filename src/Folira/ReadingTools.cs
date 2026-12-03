using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

public partial class Tools
{
    readonly ReadSessions sessions = new(policy);
    readonly ReadPagination pagination = new();
    public void Dispose() { lock (writeGate) { if (toolsDisposed) return; toolsDisposed = true; writeService?.Dispose(); } sessions.Dispose(); renders.Dispose(); nativeExcel.Dispose(); }
    [McpServerTool(Name = "open_read_session"), Description("Opt in to SHA256 reuse for repeated direct reads of one saved source. Holds source read lock (normal writes/replacement blocked), maximum 2 sessions, absolute 30-second expiry. Close promptly. No native Office cache.")]
    public CallToolResult OpenReadSession(string path, string? expectedRevision = null)
        => Guard(() => sessions.Open(path, expectedRevision));
    [McpServerTool(Name = "close_read_session"), Description("Release an explicit read session and its source lock immediately. Expired/closed ids return closed=false.")]
    public CallToolResult CloseReadSession(string sessionId) => Guard(() => new { closed = sessions.Close(sessionId) });
    static CallToolResult Guard(Func<object> action)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            return Contract.Result(id, action());
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    CallToolResult ReadPage(string path, string? expectedRevision, string? sessionId, string? continuation, int pageSize, object query, string[] limitations, CancellationToken ct, Func<string, IEnumerable<object>> read, int maxPageBytes = 220000, Func<string, object?>? metadata = null)
        => Guard(() => sessions.Use(path, expectedRevision, sessionId, ct, (source, expires) => new
        {
            source = new
            {
                path = source.Path,
                revision = source.Revision,
                locatorScope = "locators stable only within this SHA256 document revision"
            },
            readSession = new
            {
                sessionId,
                readLockHeld = sessionId is not null,
                expiresUtc = expires,
                revisionValidation = sessionId is null ? "SHA256 before and after operation" : "SHA256 reused from continuously held read-only source lease; same-handle identity/version validated"
            },
            result = pagination.Page(read(source.Path), new
            {
                path = source.Path.ToUpperInvariant(),
                query
            }, source.Revision, pageSize, continuation, limitations, ct, maxPageBytes, metadata?.Invoke(source.Path))
        }));
    [McpServerTool(Name = "read_ranges"), Description("Read 1..8 bounded XLSX ranges, max20000 coordinates. Default format=compact returns selection index + cell Address/ValueType/Value and relevant formula/raw/date fields; shared selection/locator/semantics metadata is returned once. format=detailed restores full legacy records. skipBlanks=false preserves coordinates; true skips only blank cells with no formula, retaining zero/false/empty text/errors. Stored/cache values, no recalculation. pageSize1..200, maxPageBytes1024..220000 defaults20000 for complete items-array bytes plus envelope overhead. Oversized single item returns item_limit; increase budget or reduce selection. Continuations bind all options/revision/server; repeat unchanged query.")]
    public CallToolResult ReadRanges(string path, RangeSelection[] ranges, int pageSize = 100, string? continuation = null, string? expectedRevision = null, string? sessionId = null, CancellationToken cancellationToken = default, string format = "compact", bool skipBlanks = false, int maxPageBytes = 20000)
        => ReadPage(path, expectedRevision, sessionId, continuation, pageSize, new
        {
            operation = "ranges",
            ranges,
            format,
            skipBlanks
        }, ["Stored/cache values only; freshness of cached/external values unknown", "Shared formula followers expose DerivedFormula only when translation from the master is certain, otherwise DerivedFormulaStatus; formatting/date inference is a documented subset", "Drawings, merged-cell display and visual layout are outside cell-value extraction"], cancellationToken, p => RangeItems(p, ranges, format, skipBlanks, cancellationToken), maxPageBytes, p => RangeMetadata(p, ranges, format, skipBlanks));
    static IEnumerable<object> RangeItems(string path, RangeSelection[] ranges, string format, bool skipBlanks, CancellationToken ct)
    {
        using var workbook = new WorkbookReader(path);
        foreach (var item in workbook.Ranges(ranges, ct, format, skipBlanks))
            yield return item;
    }
    static object RangeMetadata(string path, RangeSelection[] ranges, string format, bool skipBlanks)
    {
        using var workbook = new WorkbookReader(path);
        return workbook.RangeMetadata(ranges, format, skipBlanks);
    }
}
