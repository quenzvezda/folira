using ModelContextProtocol;
using System.Xml.Linq;
using System.ComponentModel;
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Identity includes process creation time and executable, never PID alone. Retaining a
// Process handle also prevents a PID-reuse race between validation and termination.
public sealed record OwnedIdentity(int Pid, long StartedUtcTicks, string Executable)
{
    [System.Runtime.InteropServices.DllImport("kernel32.dll", SetLastError = true)]
    static extern bool TerminateProcess(Microsoft.Win32.SafeHandles.SafeProcessHandle process, uint exitCode);
    public static OwnedIdentity From(Process p) => new(p.Id, p.StartTime.ToUniversalTime().Ticks, p.MainModule!.FileName!);
    // Tells whether an identity was already running when this was called. Reads only the PID and the
    // creation time: another Excel, such as the user's, may be starting or exiting right now, and its
    // executable path is unreadable then. One without a readable time matches by PID alone.
    public static Func<OwnedIdentity, bool> Running(string name)
    {
        var running = Process.GetProcessesByName(name).Select(p =>
        {
            using (p)
                try { return (p.Id, Started: (long?)p.StartTime.ToUniversalTime().Ticks); }
                catch (Exception e) when (e is InvalidOperationException or System.ComponentModel.Win32Exception) { return (p.Id, Started: null); }
        }).ToArray();
        return identity => running.Any(r => r.Id == identity.Pid && (r.Started is null || r.Started == identity.StartedUtcTicks));
    }
    public Process? Open()
    {
        Process? process = null; bool retained = false;
        try
        {
            process = Process.GetProcessById(Pid);
            _ = process.SafeHandle; // bind every identity check to the same retained process
            if (process.HasExited) return null;
            if (process.StartTime.ToUniversalTime().Ticks == StartedUtcTicks && string.Equals(process.MainModule!.FileName, Executable, StringComparison.OrdinalIgnoreCase))
            {
                retained = true; return process;
            }
        }
        catch (ArgumentException) when (process is null) { } // PID is absent
        catch (InvalidOperationException) when (ProvenExited(process)) { }
        catch (System.ComponentModel.Win32Exception) when (ProvenExited(process)) { }
        finally { if (!retained) process?.Dispose(); }
        return null;
    }
    static bool ProvenExited(Process? process)
    {
        if (process is null) return false;
        try { return process.HasExited; } catch { return false; }
    }
    public bool Stop()
    {
        using var p = Open();
        if (p is null) return false;
        if (!TerminateProcess(p.SafeHandle, 70) && !p.HasExited) return false;
        return p.WaitForExit(10000);
    }
    public bool Exited() { using var p = Open(); return p is null || p.HasExited; }
}

public sealed partial class NativeExcel : IDisposable
{
    sealed record Snapshot(string Source, string Revision, ArtifactLease Artifacts, string Path);
    readonly FilePolicy policy;
    readonly List<Snapshot> snapshots = [];
    readonly Timer timer;
    readonly TimeSpan idle;
    readonly TimeSpan timeout;
    readonly string? fake;
    Process? worker;
    OwnedIdentity? office;
    Task? stderr;
    long lastUse;
    bool disposed, quarantined;
    string? lastCleanup;
    // Strongly retain snapshots if application ownership cannot be confirmed.
    static readonly List<object> uncertain = [];
    public NativeExcel(FilePolicy policy, TimeSpan? idle = null, TimeSpan? timeout = null, string? fake = null)
    {
        this.policy = policy;
        this.idle = idle ?? TimeSpan.FromSeconds(30);
        this.timeout = timeout ?? TimeSpan.FromSeconds(90);
        this.fake = fake;
        timer = new Timer(_ => Sweep(), null, 250, 250);
    }
    internal Func<CancellationToken, Task>? BeforePublication { get; set; }
    internal int? WorkerPid => worker?.Id;
    // The capabilities view: whether Office is running and holding workbooks for this server.
    public object BriefState => new { lane = Office.Busy ? "busy-or-quarantined" : "idle", running = worker is not null, quarantined, cachedWorkbooks = snapshots.Count, lastCleanup };
    public object State => new { running = worker is not null, quarantined, cachedWorkbooks = snapshots.Count, maxCachedWorkbooks = 2, idleSeconds = idle.TotalSeconds, sourceLocksBetweenCalls = false, lastCleanup, workerMemory = Memory(worker) };
    static object? Memory(Process? process)
    {
        if (process is null) return null;
        try { process.Refresh(); return new { pid = process.Id, startedUtcTicks = process.StartTime.ToUniversalTime().Ticks, workingSetBytes = process.WorkingSet64, privateBytes = process.PrivateMemorySize64 }; }
        catch (InvalidOperationException) { return null; }
        catch (Win32Exception) { return null; }
    }
    static FoliraException Error(string code, string message) => new(code, message, "Inspect capabilities; close the native cache or retry after recovery. Sources are unchanged; after failed writes inspect the requested outputPath before retrying.");
    void Sweep()
    {
        // Take the shared lane only when idle cleanup is due: a sweep holding it, however
        // briefly, refuses a conversion or render that tries the lane at that moment
        // (immediately when LaneWait is zero). The checks are repeated under the lane.
        if (worker is null || Stopwatch.GetElapsedTime(lastUse) < idle) return;
        if (!Office.Lane.Wait(0)) return;
        try
        {
            if (worker is not null && Stopwatch.GetElapsedTime(lastUse) >= idle) CloseCoreAsync().GetAwaiter().GetResult();
        }
        catch { Console.Error.WriteLine("{\"level\":\"warning\",\"code\":\"native_idle_cleanup_failed\"}"); }
        finally { Office.Lane.Release(); }
    }
    async Task<JsonElement> LineAsync()
    {
        // ReadLine has a bounded trusted producer (our child); the response cap is checked
        // before deserialization and no document payload is logged.
        string? line = await worker!.StandardOutput.ReadLineAsync();
        if (line is null || line.Length > NativeReadLimits.MaxWorkerLineBytes) throw Error("worker_protocol_failed", "Native worker exited or exceeded its protocol limit.");
        return JsonDocument.Parse(line).RootElement.Clone();
    }
    async Task StartAsync()
    {
        if (quarantined || Office.NativeQuarantined) throw Error("cleanup_unknown", "Native cache is unavailable because prior ownership/cleanup is unconfirmed.");
        if (worker is not null) return;
        if (fake is null && (Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1" || Type.GetTypeFromProgID("Excel.Application") is null))
            throw Error("backend_unavailable", "Native Excel is disabled or unavailable.");
        NativeProgress.Report("Starting a Folira-owned Excel");
        using var parent = Process.GetCurrentProcess();
        var pi = Office.StartInfo("native-excel-worker", parent.Id.ToString(), parent.StartTime.ToUniversalTime().Ticks.ToString(), fake ?? "real");
        pi.RedirectStandardInput = true;
        var earliest = DateTime.UtcNow;
        var wasRunning = fake is null ? OwnedIdentity.Running("EXCEL") : _ => false;
        worker = Process.Start(pi)!;
        stderr = DrainAsync(worker.StandardError);
        JsonElement hello = await LineAsync();
        if (!hello.TryGetProperty("ready", out var ready) || !ready.GetBoolean()) throw Error("activation_failed", "Native Excel activation/ownership checks failed.");
        var candidate = hello.GetProperty("identity").Deserialize<OwnedIdentity>();
        if (candidate is null || (fake is null && !Path.GetFileName(candidate.Executable).Equals("EXCEL.EXE", StringComparison.OrdinalIgnoreCase))) throw Error("ownership_mismatch", "Native Excel identity is invalid.");
        using var owned = candidate.Open();
        if (owned is null) throw Error("ownership_mismatch", "Native Excel identity no longer matches a running process.");
        if (fake is null && (candidate.StartedUtcTicks < earliest.AddSeconds(-2).Ticks || wasRunning(candidate))) throw Error("ownership_mismatch", "Excel process was not newly created for this worker.");
        office = candidate;
    }
    static async Task DrainAsync(StreamReader reader) { char[] b = new char[4096]; while (await reader.ReadAsync(b) != 0) { } }
    async Task<JsonElement> SendAsync(object request)
    {
        string commandId = Guid.NewGuid().ToString("N");
        var payload = JsonSerializer.SerializeToNode(request)!.AsObject();
        payload["commandId"] = commandId;
        await worker!.StandardInput.WriteLineAsync(payload.ToJsonString());
        await worker.StandardInput.FlushAsync();
        JsonElement result = await LineAsync();
        if (!result.TryGetProperty("commandId", out var echoed) || echoed.GetString() != commandId) throw Error("worker_protocol_failed", "Native worker response command identity did not match.");
        if (!result.GetProperty("success").GetBoolean()) throw Error(result.GetProperty("code").GetString()!, "Native operation failed; the worker will be discarded. Stage: " + (result.TryGetProperty("stage", out var stage) ? stage.GetString() : "unknown") + " HRESULT: " + (result.TryGetProperty("hresult", out var hr) ? hr.ToString() : "unknown"));
        return result;
    }
    async Task<bool> RecoverAsync()
    {
        bool known = worker is null || office is not null;
        try
        {
            if (office is not null && !office.Exited()) { if (!office.Stop()) known = false; }
            if (worker is not null)
            {
                if (!worker.HasExited) worker.Kill(false);
                await worker.WaitForExitAsync();
                if (stderr is not null) await stderr;
                worker.Dispose();
            }
        }
        catch { known = false; }
        worker = null; office = null;
        lastCleanup = known ? "recovered" : "unknown";
        if (known) { foreach (var s in snapshots) s.Artifacts.Dispose(); snapshots.Clear(); }
        else { quarantined = true; Office.NativeQuarantined = true; lock (uncertain) { uncertain.AddRange(snapshots); } snapshots.Clear(); }
        return known;
    }
    async Task CloseCoreAsync()
    {
        if (worker is null) return;
        try
        {
            // Longer than the worker's own wait for Excel's exit (10 s) and its stop (10 s).
            var closed = await SendAsync(new { operation = "close" }).WaitAsync(TimeSpan.FromSeconds(30));
            await worker.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            if (office is null || !office.Exited()) throw Error("cleanup_unknown", "Owned Excel exit was not confirmed.");
            await stderr!;
            worker.Dispose(); worker = null; office = null;
            lastCleanup = closed.TryGetProperty("code", out var code) && code.GetString() == "stopped_after_quit" ? "stopped_after_quit" : "graceful";
            foreach (var s in snapshots) s.Artifacts.Dispose();
            snapshots.Clear();
        }
        catch { await RecoverAsync(); }
    }
    public async Task<object> CloseAsync(CancellationToken ct = default)
    {
        if (!await Office.EnterLaneAsync(ct)) throw Error("native_busy", Office.BusyMessage);
        try { await CloseCoreAsync(); if (quarantined || Office.NativeQuarantined) throw Error("cleanup_unknown", "Owned Excel cleanup is unconfirmed; native cache is quarantined."); return State; }
        finally { Office.Lane.Release(); }
    }
    public async Task<object> ReadAsync(string path, string sheet, string range, bool appearance, string? expected, CancellationToken ct = default, string? outputPath = null, bool numberFormatHints = false, bool detachedLinks = false)
    {
        ReadingPackage.Kind(path, ".xlsx");
        var rect = ReadingPackage.Rectangle(range);
        if (sheet.Length is < 1 or > 128) throw new InputException("sheet must be 1..128 characters.");
        NativeReadLimits.Check((long)(rect.C2 - rect.C1 + 1) * (rect.R2 - rect.R1 + 1), appearance, outputPath is not null);
        string? destination = outputPath is null ? null : policy.Authorize(outputPath);
        if (destination is not null && (!Path.GetExtension(destination).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) || destination.Equals(policy.Authorize(path), StringComparison.OrdinalIgnoreCase))) throw new InputException("The output must be a different path ending in .xlsx.");
        if (fake is null) LongPath.RequireExcelStaging(destination is null ? policy.InternalParent : Path.GetDirectoryName(destination)!, destination is not null);
        if (!await Office.EnterLaneAsync(ct)) throw Error("native_busy", Office.BusyMessage);
        try
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            using var source = policy.OpenSource(path, expected);
            using var budget = CancellationTokenSource.CreateLinkedTokenSource(ct);
            using var outputGuard = destination is null ? null : PathGuard.Open(Path.GetDirectoryName(destination)!, true);
            if (destination is not null && File.Exists(destination)) throw Error("output_exists", "Output already exists; overwriting is not supported.");
            int saveCalculation = Preflight(source.ContentPath, destination is not null, detachedLinks);
            budget.Token.ThrowIfCancellationRequested();
            // Source lock persists through validation/publication only, never across calls.
            async Task<object> Operation()
            {
                await StartAsync();
                foreach (var stale in snapshots.Where(s => s.Source.Equals(source.Path, StringComparison.OrdinalIgnoreCase) && s.Revision != source.Revision).ToArray())
                {
                    await SendAsync(new { operation = "evict", path = stale.Path });
                    snapshots.Remove(stale); stale.Artifacts.Dispose();
                }
                Snapshot? snapshot = snapshots.FirstOrDefault(s => s.Source.Equals(source.Path, StringComparison.OrdinalIgnoreCase) && s.Revision == source.Revision);
                bool reused = snapshot is not null && destination is null;
                if (snapshot is not null) { snapshots.Remove(snapshot); snapshots.Add(snapshot); }
                if (snapshot is null || destination is not null)
                {
                    if (snapshots.Count >= 2)
                    {
                        var old = snapshots[0];
                        await SendAsync(new { operation = "evict", path = old.Path });
                        snapshots.RemoveAt(0); old.Artifacts.Dispose();
                    }
                    NativeProgress.Report("Staging a disposable workbook copy");
                    var artifacts = new ArtifactLease(policy, destination is null ? null : Path.GetDirectoryName(destination));
                    snapshot = new(source.Path, source.Revision, artifacts, Path.Combine(artifacts.DirectoryPath, "working-" + artifacts.Id + ".xlsx"));
                    snapshots.Add(snapshot);
                    using var copy = new FileStream(snapshot.Path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                    source.Stream.Position = 0; await source.Stream.CopyToAsync(copy); await copy.FlushAsync();
                }
                NativeProgress.Report(destination is null ? "Excel is reading the selection" : "Excel is recalculating the copy");
                JsonElement result = await SendAsync(new { operation = destination is null ? "read" : "recalculate", path = snapshot.Path, sheet, range, appearance, saveCalculation, numberFormatHints });
                source.Verify();
                object? output = null;
                if (destination is not null)
                {
                    if (BeforePublication is not null) await BeforePublication(budget.Token);
                    // Worker closes the recalculated copy before publication. Verify its
                    // package/revision and publish without replacement on the same volume.
                    using (var verified = new SourceLease(snapshot.Path, null, policy.InternalSourceBytes))
                    {
                        using var package = ReadingPackage.Open(snapshot.Path);
                        _ = ReadingPackage.Load(package, "xl/workbook.xml");
                        output = new { path = destination, revision = verified.Revision };
                    }
                    budget.Token.ThrowIfCancellationRequested();
                    NativeProgress.Report("Publishing the recalculated workbook");
                    File.Move(snapshot.Path, destination, false);
                    snapshots.Remove(snapshot); snapshot.Artifacts.Dispose();
                }
                Capabilities.Record("excel", true);
                // calculation: stored = values as Excel loaded them, without recalculation (formulas
                // may be stale); fresh = full recalculation of the published copy. Links are never refreshed.
                return new { source = source.Identity, output, calculation = destination is null ? "stored" : "fresh", native = result, cache = new { reused, cachedWorkbooks = snapshots.Count } };
            }
            // Keep leases until actual recovery: do not abandon the in-flight Task on timeout.
            Task<object> task = Operation();
            try { return await task.WaitAsync(timeout, ct); }
            catch (Exception e)
            {
                budget.Cancel();
                bool recovered = await RecoverAsync();
                try { await task; } catch { }
                Capabilities.Record("excel", false);
                string code = e is TimeoutException ? "native_timeout" : e is OperationCanceledException ? "native_cancelled" : e is FoliraException f ? f.Code : "native_failed";
                throw Error(code, (e is FoliraException ? e.Message + " " : "Native request failed. ") + "Recovery " + (recovered ? "confirmed owned process exit." : "could not confirm cleanup; native cache quarantined.") + (destination is null ? "" : " Working-copy save/publication outcome is indeterminate; inspect the requested outputPath before retrying."));
            }
        }
        finally { lastUse = Stopwatch.GetTimestamp(); Office.Lane.Release(); }
    }
    static bool HasPathSensitiveCall(string formula)
    {
        // Mask Excel double-quoted strings and single-quoted sheet/workbook names.
        // This is a conservative token check, not a general formula evaluator.
        char[] text = formula.ToCharArray();
        char quote = '\0';
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (quote != '\0')
            {
                text[i] = ' ';
                if (c == quote)
                {
                    if (i + 1 < text.Length && text[i + 1] == quote) text[++i] = ' ';
                    else quote = '\0';
                }
            }
            else if (c is '"' or '\'') { quote = c; text[i] = ' '; }
        }
        return System.Text.RegularExpressions.Regex.IsMatch(new string(text), @"(?<![A-Z0-9_.])(?:(?:_xlfn|_xlws)\.)*(?:CELL|INFO)\s*\(", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant);
    }
    static void CheckPathSensitiveFormulas(System.IO.Compression.ZipArchive zip)
    {
        foreach (var part in zip.Entries.Where(e => e.FullName.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
        {
            using var reader = ReadingPackage.Reader(part.Open());
            char[] buffer = new char[4096];
            while (reader.Read())
            {
                if (reader.NodeType != System.Xml.XmlNodeType.Element || reader.NamespaceURI != ReadingPackage.S.NamespaceName || reader.LocalName is not ("f" or "definedName" or "calculatedColumnFormula" or "totalsRowFormula")) continue;
                using var element = reader.ReadSubtree();
                var text = new System.Text.StringBuilder();
                while (element.Read())
                {
                    if (element.NodeType is not (System.Xml.XmlNodeType.Text or System.Xml.XmlNodeType.CDATA)) continue;
                    int count;
                    while ((count = element.ReadValueChunk(buffer, 0, buffer.Length)) > 0)
                    {
                        if (text.Length + count > 64000) throw Error("item_limit", "A formula exceeds the native preflight limit.");
                        text.Append(buffer, 0, count);
                    }
                }
                if (HasPathSensitiveCall(text.ToString())) throw Error("unsupported_path_formula", "Rendering, recalculation and restructuring refuse CELL/INFO calls, including dynamic arguments, because staging changes workbook path identity.");
            }
        }
    }
    internal static int Preflight(string path, bool recalculate, bool detachedLinks = false)
    {
        using var z = ReadingPackage.Open(path);
        // Connections may refresh on open independently of UpdateLinks. Refuse these
        // packages instead of changing the document or trusting application defaults.
        if (z.Entries.Any(e => e.FullName.StartsWith("xl/macrosheets/", StringComparison.OrdinalIgnoreCase) || e.FullName.Equals("xl/connections.xml", StringComparison.OrdinalIgnoreCase) || e.FullName.StartsWith("xl/queryTables/", StringComparison.OrdinalIgnoreCase) || e.FullName.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)))
            throw Error("unsupported_native_content", "Native cache refuses macros and data connections/query tables (including refresh-on-open).");
        if (recalculate) CheckPathSensitiveFormulas(z);
        // Rendering and targeted edits detach workbook links in their private copy (WorkbookLinks).
        if (recalculate && !detachedLinks)
            foreach (var part in z.Entries.Where(e => e.FullName.StartsWith("xl/externalLinks/_rels/", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
            {
                var rels = ReadingPackage.Load(z, part.FullName);
                foreach (var rel in rels.Root!.Elements(ReadingPackage.P + "Relationship"))
                {
                    string? target = (string?)rel.Attribute("Target");
                    if (((string?)rel.Attribute("Type"))?.EndsWith("/externalLinkPath", StringComparison.OrdinalIgnoreCase) == true && (target is null || !Uri.TryCreate(target, UriKind.Absolute, out _))) throw Error("unsupported_relative_link", "Recalculation and restructuring refuse relative external workbook links because a working copy changes their base directory.");
                }
            }
        var types = ReadingPackage.Load(z, "[Content_Types].xml");
        var relations = ReadingPackage.Relationships(z, "xl/workbook.xml");
        if (types.Descendants().Attributes("ContentType").Any(a => a.Value.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase) || a.Value.Contains("macrosheet", StringComparison.OrdinalIgnoreCase)) || relations.Any(r => ((string?)r.Attribute("Type"))?.Contains("xlMacrosheet", StringComparison.OrdinalIgnoreCase) == true || ((string?)r.Attribute("Type"))?.Contains("xlIntlMacrosheet", StringComparison.OrdinalIgnoreCase) == true)) throw Error("unsupported_native_content", "Macro-enabled and Excel 4 macro sheet packages are refused.");
        var workbook = ReadingPackage.Load(z, "xl/workbook.xml");
        string? mode = (string?)workbook.Root?.Element(ReadingPackage.S + "calcPr")?.Attribute("calcMode");
        return mode == "manual" ? -4135 : mode == "autoNoTable" ? 2 : -4105;
    }
    public void Dispose()
    {
        if (disposed) return;
        timer.Dispose();
        if (!Office.Lane.Wait(TimeSpan.FromSeconds(1))) { disposed = true; quarantined = true; lock (uncertain) uncertain.Add(this); return; }
        try { disposed = true; CloseCoreAsync().GetAwaiter().GetResult(); }
        finally { Office.Lane.Release(); }
    }
}

public partial class Tools
{
    readonly NativeExcel nativeExcel = new(policy);
    readonly NativeReadCache nativeReadCache = new();
    [McpServerTool(Name = "read_native_range", Title = "Read range with Excel",
        ReadOnly = true, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Read an XLSX range through a Folira-owned Excel: in-memory values and formulas and, with "
        + "appearance=true, displayed text, effective formats, merges and view. Starts Excel on demand; "
        + "prefer read for stored values. Values are not freshly recalculated; use "
        + "recalculate_workbook for that. Paged like read; continuations never restart Excel.")]
    public async Task<CallToolResult> ReadNativeRange(string path, string sheet, string range, bool appearance = false, string? expectedRevision = null, CancellationToken cancellationToken = default, [OutputFormats] string format = "compact", bool skipBlanks = false, [PageSize] int pageSize = 200, [PageBytes] int maxPageBytes = 20000, string? continuation = null, bool numberFormatHints = false,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N");
        try
        {
            NativeReadOutput.Validate(format, pageSize, maxPageBytes);
            cancellationToken.ThrowIfCancellationRequested();
            if (continuation is not null)
            {
                using var source = policy.OpenSource(path, expectedRevision);
                if (continuation.Length is < 34 or > 4096 || continuation[32] != '.' || !Guid.TryParseExact(continuation[..32], "N", out _))
                    throw new FoliraException("invalid_cursor", "Native continuation is invalid.", "Use a continuation returned by this server.");
                string observationId = continuation[..32];
                string cursor = continuation[33..];
                var query = NativeReadOutput.Query(source.Path, sheet, range, appearance, format, skipBlanks, observationId, numberFormatHints);
                pagination.Validate(query, source.Revision, pageSize, cursor, maxPageBytes);
                using var observed = JsonDocument.Parse(nativeReadCache.Get(observationId));
                var continued = NativeReadOutput.Project(observed.RootElement, pagination, source.Path, sheet, range, appearance, format, skipBlanks, pageSize, maxPageBytes, cursor, cancellationToken, observationId, numberFormatHints);
                source.Verify();
                cancellationToken.ThrowIfCancellationRequested();
                return Contract.Result(id, continued);
            }

            var response = await nativeExcel.ReadAsync(path, sheet, range, appearance, expectedRevision, cancellationToken, numberFormatHints: numberFormatHints);
            var first = NativeReadOutput.Project(response, pagination, path, sheet, range, appearance, format, skipBlanks, pageSize, maxPageBytes, null, cancellationToken, id, numberFormatHints);
            var result = Contract.Result(id, first);
            if (result.IsError != true && first["native"]!["pagination"]!["next"] is not null)
                nativeReadCache.Store(id, JsonSerializer.SerializeToUtf8Bytes(response));
            return result;
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    // Not a tool: the idle timer closes the owned Excel. Verification closes it earlier to
    // observe cleanup.
    internal async Task<CallToolResult> CloseNativeSession(CancellationToken cancellationToken = default)
    {
        string id = Guid.NewGuid().ToString("N");
        try { return Contract.Result(id, await nativeExcel.CloseAsync(cancellationToken)); }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
    [McpServerTool(Name = "recalculate_workbook", Title = "Recalculate workbook copy",
        ReadOnly = false, Destructive = false, Idempotent = true, OpenWorld = false)]
    [Description("Fully recalculate an XLSX with native Excel and publish the result to a new outputPath; the "
        + "source is unchanged. Use it when formula caches must be fresh; read_native_range only observes "
        + "values. Returns fresh values for the selected range and formula-error locations. External links "
        + "are not refreshed; macros and data connections are refused.")]
    public async Task<CallToolResult> RecalculateWorkbook(string path, string outputPath, string sheet, string range, string? expectedRevision = null, CancellationToken cancellationToken = default,
        IProgress<ProgressNotificationValue>? progress = null)
    {
        using var progressScope = NativeProgress.Begin(progress);
        string id = Guid.NewGuid().ToString("N");
        try { return Contract.Result(id, await nativeExcel.ReadAsync(path, sheet, range, false, expectedRevision, cancellationToken, outputPath)); }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
}
