using ModelContextProtocol;
using System.ComponentModel;
using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

public record NativeRenderPlan(string? sheet);

// Cache entries hold only owned artifact-directory guards, never source file locks.
public sealed class RenderService : IDisposable
{
    sealed record Preview(string Id, string Path, string Revision, int Page, uint Width, uint Height, long Bytes);
    sealed record Entry(string Key, string Source, string Revision, ArtifactLease Lease, string PdfPath, string PdfRevision, uint PageCount, Preview[] Images, long Created, long Bytes, string Method, object? Native, string? Sheet, string? Range, bool PdfReused);
    readonly FilePolicy policy;
    readonly SemaphoreSlim lane = new(1, 1);
    readonly List<Entry> entries = [];
    readonly Timer timer;
    readonly TimeSpan ttl;
    volatile bool disposed;
    long totalBytes;
    public const int MaxEntries = 16;
    public const long MaxCacheBytes = 64_000_000;
    public RenderService(FilePolicy policy, TimeSpan? ttl = null)
    {
        this.policy = policy; this.ttl = ttl ?? TimeSpan.FromMinutes(2);
        timer = new Timer(_ => Sweep(), null, 250, 250);
    }
    internal Action<string>? SnapshotReady { get; set; }
    public object State => new { entries = entries.Count, bytes = Interlocked.Read(ref totalBytes), maxEntries = MaxEntries, maxBytes = MaxCacheBytes, absoluteSeconds = ttl.TotalSeconds, sourceLocksBetweenCalls = false, artifactIds = "server-local; invalid after clear, expiry, source revision change or server restart" };
    static FoliraException Error(string code, string message) => new(code, message, "Render the current saved source again, using its revision and an explicit supported selection.");
    void Remove(Entry entry) { entries.Remove(entry); totalBytes -= entry.Bytes; entry.Lease.Dispose(); }
    void Expire() { foreach (var entry in entries.Where(e => Stopwatch.GetElapsedTime(e.Created) >= ttl).ToArray()) Remove(entry); }
    void Sweep()
    {
        if (!lane.Wait(0)) return;
        try { Expire(); }
        catch { Console.Error.WriteLine("{\"level\":\"warning\",\"code\":\"render_cache_cleanup_failed\"}"); }
        finally { lane.Release(); }
    }
    void Ready() { ObjectDisposedException.ThrowIf(disposed, this); Expire(); }
    void Invalidate(SourceLease source) { foreach (var old in entries.Where(e => e.Source.Equals(source.Path, StringComparison.OrdinalIgnoreCase) && e.Revision != source.Revision).ToArray()) Remove(old); }
    static string HashFile(string path) { using var guard = PathGuard.Open(path, false); using var stream = PathGuard.OpenRead(path); return "sha256:" + Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant(); }
    static void CheckArtifact(string path, string revision) { if (HashFile(path) != revision) throw Error("artifact_changed", "A cached artifact changed on disk; its contents cannot be returned."); }
    static void Pages(int[] pages) { if (pages is null || pages.Length is < 1 or > 8 || pages.Any(p => p < 1) || pages.Distinct().Count() != pages.Length) throw new InputException("pages must list 1..8 distinct 1-based page numbers."); }
    static void ExcelSelection(string? sheet, string? range)
    {
        if (string.IsNullOrWhiteSpace(sheet) || sheet.Length > 128 || string.IsNullOrWhiteSpace(range)) throw new InputException("A workbook needs sheet (1..128 characters) and range.");
        // Any rectangle inside the sheet, at most 10000 cells. Deep selections are isolated
        // in the worker because export cost grows with populated rows above the print area.
        NativeRenderSelection.Validate(range);
    }
    public static void Preflight(string path, bool excel)
    {
        if (excel) _ = NativeExcel.Preflight(path, true);
        using var zip = ReadingPackage.Open(path);
        if (zip.Entries.Any(e => e.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) || e.FullName.Contains("/embeddings/", StringComparison.OrdinalIgnoreCase) || e.FullName.Contains("/activeX/", StringComparison.OrdinalIgnoreCase))) throw Error("unsupported_native_content", "Native rendering refuses macros, embedded objects and ActiveX.");
        var contentTypes = ReadingPackage.Load(zip, "[Content_Types].xml");
        if (contentTypes.Descendants().Attributes("ContentType").Any(a => a.Value.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase) || a.Value.Contains("vba", StringComparison.OrdinalIgnoreCase) || a.Value.Contains("activeX", StringComparison.OrdinalIgnoreCase) || a.Value.Contains("oleObject", StringComparison.OrdinalIgnoreCase))) throw Error("unsupported_native_content", "Native rendering refuses macro-enabled, VBA, ActiveX and embedded-object content types.");
        if (zip.Entries.Any(e => e.FullName.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase))) throw Error("unsupported_native_content", "Native rendering refuses external workbook, DDE and OLE link parts.");
        foreach (var part in zip.Entries.Where(e => e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            var xml = ReadingPackage.Load(zip, part.FullName);
            // Word web hyperlinks (the class edit_word writes) are navigational: Word does not fetch them on open, print or PDF export.
            if (xml.Descendants(ReadingPackage.P + "Relationship").Any(r => string.Equals((string?)r.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) && (excel || !PackageWriter.IsWordWebHyperlink(zip, part.FullName, r)))) throw Error("unsupported_native_content", "Native rendering refuses external relationships other than Word http/https/mailto hyperlinks, including linked images, templates and workbooks.");
        }
        if (excel) return;
        foreach (var part in zip.Entries.Where(e => e.FullName.StartsWith("word/", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            var xml = ReadingPackage.Load(zip, part.FullName); var w = ReadingPackage.W;
            if (xml.Descendants().Any(e => e.Name == w + "altChunk" || e.Name == w + "object" || e.Name == w + "control")) throw Error("unsupported_native_content", "Native Word rendering refuses altChunk, objects and controls.");
            // Complex fields can split instructions across runs: refuse them rather
            // than attempting a token filter that can miss DDE/INCLUDE* instructions.
            if (xml.Descendants(w + "fldChar").Any() || xml.Descendants(w + "instrText").Any()) throw Error("unsupported_native_content", "Native Word rendering supports only simple PAGE/NUMPAGES fields.");
            if (xml.Descendants(w + "fldSimple").Any(e => !new[] { "PAGE", "NUMPAGES" }.Contains(((string?)e.Attribute(w + "instr") ?? "").Trim(), StringComparer.OrdinalIgnoreCase))) throw Error("unsupported_native_content", "Native Word rendering supports only simple PAGE/NUMPAGES fields.");
        }
    }
    async Task<Entry> Prepare(SourceLease source, string? sheet, string? range, int[] pages, int width, int height, CancellationToken ct)
    {
        string extension = Path.GetExtension(source.Path).ToLowerInvariant(); bool excel = extension == ".xlsx";
        string key = JsonSerializer.Serialize(new { source.Path, source.Revision, sheet, range, pages, width, height });
        Invalidate(source);
        var cached = entries.FirstOrDefault(e => e.Key == key);
        if (cached is not null)
        {
            try
            {
                CheckArtifact(cached.PdfPath, cached.PdfRevision);
                foreach (var image in cached.Images) CheckArtifact(image.Path, image.Revision);
                source.Verify(); return cached;
            }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or FoliraException) { Remove(cached); }
        }
        ArtifactLease? artifacts = new(policy);
        try
        {
            string pdf = Path.Combine(artifacts.DirectoryPath, extension == ".pdf" ? "source.pdf" : "preview.pdf");
            object? native = null;
            string method = extension == ".pdf" ? "local PDF → Windows.Data.Pdf; explicit selected pages" : excel ? "native selected worksheet print area, fit to one PDF page (one page wide and paginated down when Excel cannot fit it at 10% minimum zoom) → Windows.Data.Pdf; print layout including page margins; not an exact pixel crop" : "native complete Word print-layout PDF → Windows.Data.Pdf; explicit selected pages";
            if (excel && NativeRenderSelection.Isolated(range)) method += "; " + NativeRenderSelection.IsolationMethod;
            var pdfSource = entries.LastOrDefault(e => e.Source.Equals(source.Path, StringComparison.OrdinalIgnoreCase) && e.Revision == source.Revision && e.Sheet == sheet && e.Range == range);
            bool pdfReused = false;
            if (pdfSource is not null)
            {
                try
                {
                    using var verified = new SourceLease(pdfSource.PdfPath, pdfSource.PdfRevision);
                    using var copy = new FileStream(pdf, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                    await verified.Stream.CopyToAsync(copy, ct); verified.Verify(); native = pdfSource.Native; pdfReused = true;
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException or FoliraException)
                {
                    Remove(pdfSource); pdfSource = null; File.Delete(pdf);
                }
            }
            if (pdfSource is null && extension == ".pdf")
            {
                if (source.Stream.Length > Pdf.MaxBytes) throw Error("pdf_limit", "PDF exceeds the 32 MB rendering limit.");
                using var copy = new FileStream(pdf, FileMode.CreateNew, FileAccess.Write, FileShare.None); source.Stream.Position = 0; await source.Stream.CopyToAsync(copy, ct);
            }
            else if (pdfSource is null)
            {
                Preflight(source.ContentPath, excel);
                NativeProgress.Report("Staging a read-only snapshot");
                string snapshot = Path.Combine(artifacts.DirectoryPath, "source" + extension);
                using (var copy = new FileStream(snapshot, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { source.Stream.Position = 0; await source.Stream.CopyToAsync(copy, ct); }
                SourceLease? snapshotLease = new SourceLease(snapshot, source.Revision, policy.MaxSourceBytes);
                try
                {
                    snapshotLease.Verify(); SnapshotReady?.Invoke(snapshot);
                    var retained = artifacts; var retainedSnapshot = snapshotLease;
                    string result = await Office.RunAsync(excel ? "excel" : "word", snapshot, pdf, range ?? "A1:A1", cancellationToken: ct,
                        onLateCompletion: () => { retainedSnapshot.Dispose(); retained.Dispose(); }, renderPlan: new(sheet));
                    using var response = JsonDocument.Parse(result); var root = response.RootElement;
                    if (root.TryGetProperty("resourcesRetained", out var running) && running.GetBoolean())
                    {
                        // Transfer both the snapshot content lock and directory guards.
                        artifacts = null; snapshotLease = null;
                    }
                    if (!root.GetProperty("success").GetBoolean()) throw Error(root.TryGetProperty("code", out var code) && code.ValueKind == JsonValueKind.String ? code.GetString()! : "native_failed", "Native PDF export did not complete; no final output is published. If ownership/exit is unknown the native lane and snapshot remain quarantined.");
                    snapshotLease!.Verify(); native = root.Clone();
                }
                finally { snapshotLease?.Dispose(); }
                File.Delete(snapshot); // only after actual confirmed Office exit and lease release
            }
            source.Verify(); ct.ThrowIfCancellationRequested();
            using var pdfLease = new SourceLease(pdf, null);
            if (pages.Length > 0) NativeProgress.Report("Rasterizing the selected pages");
            var raster = await Pdf.RenderSelectedAsync(pdf, artifacts!.DirectoryPath, pages, width, height, ct);
            var images = raster.Images.Select((image, i) => new Preview(Guid.NewGuid().ToString("N"), image.Path, HashFile(image.Path), pages[i], image.Width, image.Height, new FileInfo(image.Path).Length)).ToArray();
            pdfLease.Verify(); source.Verify(); ct.ThrowIfCancellationRequested(); ObjectDisposedException.ThrowIf(disposed, this);
            long bytes = pdfLease.Stream.Length + images.Sum(i => i.Bytes);
            if (bytes > MaxCacheBytes) throw Error("render_cache_limit", "PDF and selected PNGs exceed the 64 MB render cache budget.");
            while (entries.Count >= MaxEntries || totalBytes + bytes > MaxCacheBytes) Remove(entries[0]);
            var entry = new Entry(key, source.Path, source.Revision, artifacts, pdf, pdfLease.Revision, raster.PageCount, images, Stopwatch.GetTimestamp(), bytes, method, native, sheet, range, pdfReused);
            entries.Add(entry); totalBytes += bytes; artifacts = null; return entry;
        }
        finally { artifacts?.Dispose(); }
    }
    object Metadata(Entry entry, bool hit, bool openElsewhere = false) => new
    {
        source = openElsewhere ? new { path = entry.Source, revision = entry.Revision, openElsewhere = SourceLease.OpenElsewhereNote } : (object)new { path = entry.Source, revision = entry.Revision },
        target = new { sheet = entry.Sheet, range = entry.Range, pages = entry.Images.Select(i => i.Page).ToArray(), pdfPageCount = entry.PageCount },
        method = entry.Method,
        artifacts = entry.Images.Select(i => new { id = i.Id, mimeType = "image/png", revision = i.Revision, page = i.Page, width = i.Width, height = i.Height, bytes = i.Bytes }).ToArray(),
        cache = new { hit, pdfReused = entry.PdfReused || hit, remainingSeconds = Math.Max(0, ttl.TotalSeconds - Stopwatch.GetElapsedTime(entry.Created).TotalSeconds), absoluteSeconds = ttl.TotalSeconds, sourceLocksBetweenCalls = false, retention = "bounded process-local cache; retrieve one PNG by id; source revision revalidated on every call" },
        native = entry.Native,
        semantics = "Saved source remains unchanged. Excel print layout may recalculate on open; external content is refused, not refreshed. Original embedded images use read_word_image, separately from page rendering."
    };
    public async Task<object> RenderPages(string path, int[] pages, int width, int height, string? expected, CancellationToken ct)
    {
        Pages(pages); Pdf.Dimensions(width, height);
        string pagesExtension = Path.GetExtension(path).ToLowerInvariant(); if (pagesExtension == ".xlsx") throw new InputException("render_pages accepts .docx and .pdf.", "Render a workbook with render_range."); if (pagesExtension is not (".docx" or ".pdf")) throw Contract.UnsupportedFormat(path, ".docx and .pdf");
        await lane.WaitAsync(ct);
        try
        {
            Ready(); using var source = policy.OpenRenderSource(path, expected);
            var previous = entries.FirstOrDefault(e => e.Source.Equals(source.Path, StringComparison.OrdinalIgnoreCase) && e.Revision == source.Revision && e.Key == JsonSerializer.Serialize(new { source.Path, source.Revision, sheet = (string?)null, range = (string?)null, pages, width, height }));
            var entry = await Prepare(source, null, null, pages, width, height, ct); return Metadata(entry, ReferenceEquals(previous, entry), source.OpenElsewhere);
        }
        finally { if (disposed) ClearCore(); lane.Release(); }
    }
    public async Task<object> RenderRange(string path, string sheet, string range, int width, int height, string? expected, CancellationToken ct, int[]? pages = null)
    {
        pages ??= [1];
        ReadingPackage.Kind(path, ".xlsx"); ExcelSelection(sheet, range); Pages(pages); Pdf.Dimensions(width, height);
        await lane.WaitAsync(ct);
        try
        {
            Ready(); using var source = policy.OpenRenderSource(path, expected);
            string key = JsonSerializer.Serialize(new { source.Path, source.Revision, sheet, range, pages, width, height }); var previous = entries.FirstOrDefault(e => e.Key == key);
            var entry = await Prepare(source, sheet, range, pages, width, height, ct); return Metadata(entry, ReferenceEquals(previous, entry), source.OpenElsewhere);
        }
        finally { if (disposed) ClearCore(); lane.Release(); }
    }
    public async Task<(object Metadata, byte[] Bytes)> Retrieve(string id, string? expected, CancellationToken ct)
    {
        if (!Guid.TryParseExact(id, "N", out _)) throw new InputException("Use the artifact ID returned by a render tool, not a path.");
        await lane.WaitAsync(ct);
        try
        {
            Ready(); var entry = entries.FirstOrDefault(e => e.Images.Any(i => i.Id == id)) ?? throw Error("artifact_unavailable", "Artifact is unknown, expired, cleared or belongs to another server.");
            using var source = policy.OpenRenderSource(entry.Source, expected);
            if (source.Revision != entry.Revision) { Invalidate(source); throw Error("stale_artifact", "Artifact refers to an earlier source revision and cannot be retrieved."); }
            var image = entry.Images.Single(i => i.Id == id);
            byte[] bytes;
            try { bytes = await ReadImage(image, ct); }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or FoliraException) { Remove(entry); throw Error("artifact_changed", "Cached PNG changed or became inaccessible; its cache entry was removed. Render the source again."); }
            source.Verify(); ct.ThrowIfCancellationRequested();
            return (new { source = new { path = entry.Source, revision = entry.Revision }, artifact = new { id = image.Id, mimeType = "image/png", revision = image.Revision, page = image.Page, width = image.Width, height = image.Height, bytes = image.Bytes }, method = entry.Method }, bytes);
        }
        finally { if (disposed) ClearCore(); lane.Release(); }
    }
    static async Task<byte[]> ReadImage(Preview image, CancellationToken ct)
    {
        using var guard = PathGuard.Open(image.Path, false); using var stream = PathGuard.OpenRead(image.Path);
        if (stream.Length > 8_000_000) throw Error("image_limit", "Cached PNG exceeds the inline limit.");
        byte[] bytes = new byte[(int)stream.Length]; await stream.ReadExactlyAsync(bytes, ct);
        if ("sha256:" + Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant() != image.Revision) throw Error("artifact_changed", "A cached artifact changed on disk.");
        return bytes;
    }
    public async Task<object> Export(string path, string outputPath, string? sheet, string? range, string? expected, CancellationToken ct)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant(); if (ext is not (".xlsx" or ".docx")) throw Contract.UnsupportedFormat(path, ".xlsx and .docx");
        if (ext == ".xlsx") ExcelSelection(sheet, range); else if (sheet is not null || range is not null) throw new InputException("sheet and range apply only to .xlsx; omit them for a .docx export.");
        string destination = policy.Authorize(outputPath); ReadingPackage.Kind(destination, ".pdf");
        await lane.WaitAsync(ct);
        try
        {
            Ready(); using var parent = PathGuard.Open(Path.GetDirectoryName(destination)!, true);
            if (File.Exists(destination)) throw Error("output_exists", "PDF output already exists; export never overwrites a file.");
            using var source = policy.OpenRenderSource(path, expected);
            var entry = await Prepare(source, sheet, range, [], 1200, 1600, ct);
            using var stage = new ArtifactLease(policy, Path.GetDirectoryName(destination)); string staged = Path.Combine(stage.DirectoryPath, "preview.pdf");
            using (var from = PathGuard.OpenRead(entry.PdfPath)) using (var to = new FileStream(staged, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { await from.CopyToAsync(to, ct); to.Flush(true); }
            long outputBytes;
            using (var verify = new SourceLease(staged, entry.PdfRevision)) { verify.Verify(); outputBytes = verify.Stream.Length; }
            source.Verify(); ct.ThrowIfCancellationRequested(); ObjectDisposedException.ThrowIf(disposed, this);
            NativeProgress.Report("Publishing the PDF");
            File.Move(staged, destination, false);
            // No cancellation point after publication: the returned hash describes the
            // verified bytes moved without overwrite, rather than a false cancelled save.
            return new { source = source.Identity, output = new { path = destination, revision = entry.PdfRevision, mimeType = "application/pdf", bytes = outputBytes, pageCount = entry.PageCount }, target = new { sheet, range }, method = entry.Method, publication = "verified same-volume nonoverwrite move; persisted PDF is retained until explicitly deleted", native = entry.Native };
        }
        finally { if (disposed) ClearCore(); lane.Release(); }
    }
    void ClearCore() { foreach (var entry in entries.ToArray()) Remove(entry); }
    public async Task<object> Clear(CancellationToken ct)
    {
        await lane.WaitAsync(ct); try { Ready(); int count = entries.Count; ClearCore(); return new { cleared = count, state = State }; } finally { lane.Release(); }
    }
    public void Dispose()
    {
        disposed = true; timer.Dispose();
        if (!lane.Wait(0)) return; // active operation owns cleanup in its finally
        try { ClearCore(); } finally { lane.Release(); }
    }
}

public partial class Tools
{
    readonly RenderService renders = new(policy);
    internal RenderService Renders => renders;
    [McpServerTool(Name = "render_pages", Title = "Render document pages",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Render 1..8 explicit 1-based DOCX/PDF pages to bounded PNG artifacts, preserving requested order. Returns metadata/IDs; retrieve a single image with get_render_artifact. DOCX uses native complete PDF export; direct PDF needs no Office. PNG bounds 64..2400; PDF max32MB; revision-aware cache expires after120s.")]
    public async Task<CallToolResult> RenderPages(string path, int[] pages, int maxWidth = 1200, int maxHeight = 1600, string? expectedRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N"); try { return Contract.Result(id, await renders.RenderPages(path, pages, maxWidth, maxHeight, expectedRevision, cancellationToken)); } catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "render_range", Title = "Render workbook range",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Render a visible XLSX sheet range as native Excel print layout to PNG artifacts; returns "
        + "metadata and IDs, fetch images with get_render_artifact. Fits one page, or one page wide and "
        + "paginated down; pages selects pages (default [1]). Not a pixel crop. Selections starting below "
        + "row 200 render from a copy with the rows above cleared.")]
    public async Task<CallToolResult> RenderRange(string path, string sheet, string range, int maxWidth = 1200, int maxHeight = 1600, string? expectedRevision = null, CancellationToken cancellationToken = default, int[]? pages = null,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N"); try { return Contract.Result(id, await renders.RenderRange(path, sheet, range, maxWidth, maxHeight, expectedRevision, cancellationToken, pages)); } catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "get_render_artifact", Title = "Get render artifact",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Retrieve one inline PNG (max8MB) by this server's render artifact ID. Reopens the authorized saved source and verifies current SHA256 even when expectedRevision is omitted. Refuses expired/cleared/stale IDs and modified artifact bytes. Original Word embedded-image extraction is read_word_image.")]
    public async Task<CallToolResult> GetRenderArtifact(string artifactId, string? expectedRevision = null, CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N"); try { var item = await renders.Retrieve(artifactId, expectedRevision, cancellationToken); return Contract.Result(id, item.Metadata, image: ImageContentBlock.FromBytes(item.Bytes, "image/png")); } catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "export_pdf", Title = "Export PDF",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Export a DOCX (all pages) or a visible XLSX sheet range to a new .pdf at an absent outputPath, "
        + "using native Office on a read-only snapshot. Excel selections follow the render_range rules. "
        + "Returns the persisted path, revision and page count, never PDF bytes. Never overwrites.")]
    public async Task<CallToolResult> ExportPdf(string path, string outputPath, string? sheet = null, string? range = null, string? expectedRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N"); try { return Contract.Result(id, await renders.Export(path, outputPath, sheet, range, expectedRevision, cancellationToken)); } catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "clear_render_cache", Title = "Clear render cache",
        ReadOnly = false, Destructive = true, Idempotent = true, OpenWorld = false)]
    [Description("Clear this server's render cache, deleting only its known artifacts and invalidating IDs. Does "
        + "not delete persisted export_pdf outputs or checkpoints, close the native Excel cache, or "
        + "activate Office.")]
    public async Task<CallToolResult> ClearRenderCache(CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N"); try { return Contract.Result(id, await renders.Clear(cancellationToken)); } catch (Exception e) { return Contract.Result(id, error: e); }
    }
}
