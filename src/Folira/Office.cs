using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Folira;

public static class Office
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    public static ProcessStartInfo StartInfo(params string[] args)
    {
        var exe = Environment.ProcessPath!;
        var p = new ProcessStartInfo(exe)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        if (Path.GetFileNameWithoutExtension(exe).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            p.ArgumentList.Add(typeof(Program).Assembly.Location);
        foreach (var arg in args)
            p.ArgumentList.Add(arg);
        return p;
    }

    internal static readonly SemaphoreSlim Lane = new(1, 1);
    // An uncertain native termination is a lifetime latch: retain leases and refuse reuse.
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, Action> uncertainLeases = new();
    internal static volatile bool NativeQuarantined;
    public static bool Busy => Lane.CurrentCount == 0 || NativeQuarantined;
    public static async Task<string> RunAsync(string kind, string input, string output, string range, bool benchmark = false,
        string? requestId = null, CancellationToken cancellationToken = default, Action? onLateCompletion = null,
        TimeSpan? timeoutOverride = null, bool testWorker = false, bool testUnknown = false)
    {
        requestId ??= Guid.NewGuid().ToString("N");
        string Failure(string code, bool running = false, int? pid = null) => JsonSerializer.Serialize(new { success = false, requestId, code, workMayStillBeRunning = running, workerPid = pid, state = code == "cleanup_unknown" ? "quarantined-cleanup-unknown" : running ? "quarantined-until-worker-exit" : "stopped-or-not-started" });
        if (!testWorker && (Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1" || Type.GetTypeFromProgID(kind == "excel" ? "Excel.Application" : "Word.Application") is null))
        {
            return Failure("backend_unavailable");
        }
        if (NativeQuarantined) return Failure("cleanup_unknown", true);
        cancellationToken.ThrowIfCancellationRequested();
        if (!await Lane.WaitAsync(0, cancellationToken)) return Failure("native_busy");
        // Quarantine can change between the first check and acquiring the shared lane.
        if (NativeQuarantined) { Lane.Release(); return Failure("cleanup_unknown", true); }
        Process? process = null;
        try
        {
            process = Process.Start(testWorker ? StartInfo("test-worker", input) : StartInfo("office-worker", kind, input, output, range, benchmark ? "benchmark" : "render", requestId))!;
        }
        catch { Lane.Release(); throw; }
        int workerPid = process.Id;
        bool cleanupUnknown = false;
        string Unknown()
        {
            cleanupUnknown = true;
            if (onLateCompletion is not null) uncertainLeases[requestId] = onLateCompletion;
            if (!testWorker) Capabilities.Record(kind, false);
            return Failure("cleanup_unknown", true, workerPid);
        }
        async Task<string> DrainAsync(StreamReader reader)
        {
            var text = new System.Text.StringBuilder();
            char[] buffer = new char[4096];
            int count;
            while ((count = await reader.ReadAsync(buffer)) != 0)
                if (text.Length < 64_000) text.Append(buffer, 0, Math.Min(count, 64_000 - text.Length));
            return text.ToString();
        }
        async Task<string> CompleteAsync()
        {
            try
            {
                var stdout = DrainAsync(process.StandardOutput);
                var stderr = DrainAsync(process.StandardError); // never log worker exception/document payloads
                await process.WaitForExitAsync();
                string result = await stdout;
                await stderr;
                if (string.IsNullOrWhiteSpace(result)) return testWorker && !testUnknown ? Failure("worker_failed") : Unknown();
                try
                {
                    using var doc = JsonDocument.Parse(result);
                    bool success = doc.RootElement.GetProperty("success").GetBoolean();
                    if (!testWorker) Capabilities.Record(kind, success);
                    if (!testWorker && doc.RootElement.TryGetProperty("ownershipProven", out var ownership) && ownership.GetBoolean()
                        && doc.RootElement.GetProperty("ownedProcessExited").ValueKind != JsonValueKind.True)
                    {
                        // The worker ended but its owned application has not: keep the lane and
                        // source/artifact leases until that exact process exits, without killing it.
                        int officePid = doc.RootElement.GetProperty("officePid").GetInt32();
                        try { using var owned = Process.GetProcessById(officePid); await owned.WaitForExitAsync(); }
                        catch (ArgumentException) { }
                        return Failure("native_cleanup_delayed");
                    }
                    if (!testWorker && doc.RootElement.GetProperty("ownedProcessExited").ValueKind != JsonValueKind.True)
                        return Unknown();
                    return result.Trim();
                }
                catch { return testWorker && !testUnknown ? Failure("worker_protocol_failed") : Unknown(); }
            }
            catch { return testWorker && !testUnknown ? Failure("worker_failed") : Unknown(); }
            finally { process.Dispose(); if (!cleanupUnknown) Lane.Release(); }
        }
        Task<string> completion = CompleteAsync();
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(timeoutOverride ?? TimeSpan.FromSeconds(90));
        try { return await completion.WaitAsync(timeout.Token); }
        catch (OperationCanceledException)
        {
            // No second worker can enter until the first exits and both pipes drain.
            _ = completion.ContinueWith(_ => { if (!cleanupUnknown) onLateCompletion?.Invoke(); }, CancellationToken.None, TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
            if (!testWorker) Capabilities.Record(kind, false);
            return Failure(cancellationToken.IsCancellationRequested ? "native_cancelled" : "native_timeout", true, workerPid);
        }
    }

    public static int Worker(string[] args)
    {
        int exit = 1;
        var thread = new Thread(() =>
        {
            exit = Execute(args);
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();
        return exit;
    }

    static int Execute(string[] args)
    {
        var refs = new List<object>();
        dynamic? app = null;
        dynamic? document = null;
        uint pid = 0;
        bool success = false;
        string? error = null;
        object? previousSecurity = null, previousVisible = null, previousAlerts = null, previousAsk = null, previousEvents = null;
        string? version = null;
        bool macrosDisabled = false, linksDisabled = false;
        double openMs = 0, exportMs = 0;
        var readMs = new List<double>();
        long officePeak = 0, workerPeak = 0;
        object? observed = null;
        long nativeIdle = 0, nativePrivate = 0;
        int? sourcePageCount = null;
        dynamic? wordOptions = null;
        bool? previousUpdateLinks = null;
        var before = Process.GetProcesses().Select(p =>
        {
            using (p)
                return p.Id;
        }).ToHashSet();
        var clock = Stopwatch.StartNew();
        T Keep<T>(T value)
            where T : class
        {
            refs.Add(value);
            return value;
        }

        try
        {
            if (args.Length != 6)
                throw new ArgumentException("Worker expects kind,input,output,range");
            bool excel = args[0] == "excel";
            string input = Path.GetFullPath(args[1]);
            if (!Path.GetExtension(input).Equals(excel ? ".xlsx" : ".docx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Only .xlsx/.docx accepted");
            string output = Path.GetFullPath(args[2]);
            Directory.CreateDirectory(Path.GetDirectoryName(output)!);
            var type = Type.GetTypeFromProgID(excel ? "Excel.Application" : "Word.Application") ?? throw new InvalidOperationException("Office COM registration unavailable");
            app = Keep(Activator.CreateInstance(type)!);
            if (excel)
                GetWindowThreadProcessId(new IntPtr((int)app.Hwnd), out pid);
            else
            {
                previousSecurity ??= app.AutomationSecurity;
                app.AutomationSecurity = 3; // before any blank template/document can be opened
                dynamic initialDocuments = Keep((object)app.Documents);
                dynamic blank = Keep((object)initialDocuments.Add());
                dynamic window = Keep((object)blank.ActiveWindow);
                GetWindowThreadProcessId(new IntPtr((int)window.Hwnd), out pid);
                blank.Close(false);
            }

            if (pid == 0 || before.Contains((int)pid))
                throw new InvalidOperationException("Cannot prove newly created Office process ownership; native work refused");
            version = (string)app.Version;
            previousSecurity ??= app.AutomationSecurity;
            previousVisible = app.Visible;
            previousAlerts = app.DisplayAlerts;
            if (excel) { previousAsk = app.AskToUpdateLinks; previousEvents = app.EnableEvents; }
            app.Visible = false;
            app.AutomationSecurity = 3;
            macrosDisabled = (int)app.AutomationSecurity == 3; // msoAutomationSecurityForceDisable
            if (excel)
            {
                app.DisplayAlerts = false;
                app.AskToUpdateLinks = false;
                app.EnableEvents = false;
                linksDisabled = !(bool)app.AskToUpdateLinks;
                dynamic books = Keep((object)app.Workbooks);
                var opening = Stopwatch.StartNew();
                document = Keep((object)books.Open(input, UpdateLinks: 0, ReadOnly: true, IgnoreReadOnlyRecommended: true, AddToMru: false));
                openMs = opening.Elapsed.TotalMilliseconds;
                dynamic sheets = Keep((object)document.Worksheets);
                dynamic sheet = Keep((object)sheets[1]);
                if (args[4] != "benchmark") Contract.Range(args[3]);
                if (!Regex.IsMatch(args[3], @"^[A-Z]{1,3}[1-9][0-9]{0,5}:[A-Z]{1,3}[1-9][0-9]{0,5}$"))
                    throw new ArgumentException("Range must be a bounded A1:B10 rectangle");
                dynamic range = Keep((object)sheet.Range[args[3]]);
                if ((double)range.CountLarge > 10000)
                    throw new ArgumentException("Render limit 10000 cells");
                for (int i = 0; i < 5; i++)
                {
                    var reading = Stopwatch.StartNew();
                    object values = range.Value2;
                    readMs.Add(reading.Elapsed.TotalMilliseconds);
                }

                if (args[4] == "benchmark")
                {
                    dynamic known = Keep((object)sheet.Range["B2:D2"]);
                    object[,] knownValues = known.Value2;
                    observed = new object?[]
                    {
                        knownValues[1, 1],
                        knownValues[1, 2],
                        knownValues[1, 3]
                    };
                }

                dynamic setup = Keep((object)sheet.PageSetup);
                setup.PrintArea = args[4] == "benchmark" ? "A1:L20" : args[3];
                setup.Zoom = false;
                setup.FitToPagesWide = 1;
                setup.FitToPagesTall = 1;
                var exporting = Stopwatch.StartNew();
                sheet.ExportAsFixedFormat(0, output, 0, true, false, 1, 1, false);
                exportMs = exporting.Elapsed.TotalMilliseconds;
            }
            else
            {
                app.DisplayAlerts = 0;
                wordOptions = Keep((object)app.Options);
                previousUpdateLinks = (bool)wordOptions.UpdateLinksAtOpen;
                wordOptions.UpdateLinksAtOpen = false;
                linksDisabled = !(bool)wordOptions.UpdateLinksAtOpen;
                dynamic documents = Keep((object)app.Documents);
                var opening = Stopwatch.StartNew();
                document = Keep((object)documents.Open(input, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false, OpenAndRepair: false, NoEncodingDialog: true));
                openMs = opening.Elapsed.TotalMilliseconds;
                sourcePageCount = (int)document.ComputeStatistics(2);
                var exporting = Stopwatch.StartNew();
                document.ExportAsFixedFormat(output, 17, false, 0, 3, 1, 1, 0, true, true, 0, true, true, false);
                exportMs = exporting.Elapsed.TotalMilliseconds;
            }

            if (!File.Exists(output) || new FileInfo(output).Length == 0)
                throw new IOException("PDF export returned no artifact");
            if (args[4] == "benchmark")
                Thread.Sleep(1000);
            using (var native = Process.GetProcessById((int)pid))
            {
                officePeak = native.PeakWorkingSet64;
                nativeIdle = native.WorkingSet64;
                nativePrivate = native.PrivateMemorySize64;
            }

            using (var worker = Process.GetCurrentProcess())
                workerPeak = worker.PeakWorkingSet64;
            success = true;
        }
        catch (Exception e)
        {
            error = "Native operation failed (" + e.GetType().Name + ")";
        }
        finally
        {
            if (document != null)
                try
                {
                    document.Close(false);
                }
                catch (Exception)
                {
                    success = false;
                    error = "Native close failed";
                }

            if (wordOptions is not null && previousUpdateLinks.HasValue)
                try
                {
                    wordOptions.UpdateLinksAtOpen = previousUpdateLinks.Value;
                }
                catch (Exception)
                {
                    success = false;
                    error = "Restore Word link option failed";
                }

            if (app is not null && previousSecurity is not null)
                try
                {
                    app.AutomationSecurity = previousSecurity;
                    if (previousVisible is not null) app.Visible = previousVisible;
                    if (previousAlerts is not null) app.DisplayAlerts = previousAlerts;
                    if (previousAsk is not null) app.AskToUpdateLinks = previousAsk;
                    if (previousEvents is not null) app.EnableEvents = previousEvents;
                }
                catch { success = false; error = "Restore Office settings failed"; }

            // Quit only an application whose process did not exist before activation.
            if (app is not null && pid != 0 && !before.Contains((int)pid))
                try
                {
                    app!.Quit();
                }
                catch (Exception)
                {
                    success = false;
                    error = "Native quit failed";
                }

            for (int i = refs.Count - 1; i >= 0; i--)
                if (refs[i] is not null && Marshal.IsComObject(refs[i]!))
                    try
                    {
                        Marshal.FinalReleaseComObject(refs[i]!);
                    }
                    catch
                    {
                    }

            refs.Clear();
            document = null;
            app = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        bool? exited = null;
        if (pid != 0 && !before.Contains((int)pid))
            try
            {
                using var owned = Process.GetProcessById((int)pid);
                exited = owned.WaitForExit(10000);
            }
            catch (ArgumentException)
            {
                exited = true;
            }

        if (exited != true)
        {
            success = false;
            error ??= "Owned Office process exit was not confirmed; cleanup incomplete";
        }

        Console.WriteLine(JsonSerializer.Serialize(new { success, requestId = args.LastOrDefault(), workMayStillBeRunning = false, activation = success ? "tested" : "failed", application = args.FirstOrDefault(), version, officePid = pid, ownershipProven = pid != 0 && !before.Contains((int)pid), ownedProcessExited = exited, elapsedMs = clock.Elapsed.TotalMilliseconds, apartment = Thread.CurrentThread.GetApartmentState().ToString(), macrosDisabled, externalLinkUpdatesDisabled = linksDisabled, openMs, repeatedReadMs = readMs, exportMs, officePeakWorkingSetBytes = officePeak, workerPeakWorkingSetBytes = workerPeak, officeIdleWorkingSetBytes = nativeIdle, officePrivateBytes = nativePrivate, observedValues = observed, sourcePageCount, clipboard = "never accessed", error }));
        return success && exited == true ? 0 : 1;
    }
}
