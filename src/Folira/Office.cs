using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Folira;

public static class Office
{
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
    // The executable that hosts serve and the Office workers: this process by default. The
    // separate verification host points it at the real folira.exe, so in-process checks still
    // start the product binary for servers and workers.
    internal static string ProductExecutable { get; set; } = Environment.ProcessPath!;

    public static ProcessStartInfo StartInfo(params string[] args) => StartInfo(ProductExecutable, args);

    static ProcessStartInfo StartInfo(string exe, string[] args)
    {
        var p = new ProcessStartInfo(exe)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        if (Path.GetFileNameWithoutExtension(exe).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            p.ArgumentList.Add(System.Reflection.Assembly.GetEntryAssembly()!.Location);
        foreach (var arg in args)
            p.ArgumentList.Add(arg);
        return p;
    }

    internal static readonly SemaphoreSlim Lane = new(1, 1);
    // How long a native request waits for the shared lane before it is refused with
    // native_busy. Closing the idle native cache or finishing an earlier render can hold the
    // lane for several seconds; a short wait turns that into a delay instead of a failure.
    // Lifecycle checks set it to zero to observe the refusal itself.
    internal static TimeSpan LaneWait { get; set; } = TimeSpan.FromSeconds(30);
    internal static string BusyMessage => LaneWait > TimeSpan.Zero
        ? FormattableString.Invariant($"Another native operation was still running after waiting {LaneWait.TotalSeconds:0} seconds.")
        : "Another native operation is running.";
    internal static async Task<bool> EnterLaneAsync(CancellationToken cancellationToken)
    {
        if (await Lane.WaitAsync(0, cancellationToken)) return true;
        if (LaneWait <= TimeSpan.Zero) return false;
        NativeProgress.Report("Waiting for another native operation to finish");
        return await Lane.WaitAsync(LaneWait, cancellationToken);
    }
    // An uncertain native termination is a lifetime latch: retain leases and refuse reuse.
    static readonly System.Collections.Concurrent.ConcurrentDictionary<string, Action> uncertainLeases = new();
    internal static volatile bool NativeQuarantined;
    public static bool Busy => Lane.CurrentCount == 0 || NativeQuarantined;
    public static async Task<string> RunAsync(string kind, string input, string output, string range, bool benchmark = false,
        string? requestId = null, CancellationToken cancellationToken = default, Action? onLateCompletion = null,
        TimeSpan? timeoutOverride = null, bool testWorker = false, bool testUnknown = false, NativeRenderPlan? renderPlan = null, bool encryptedFixture = false, string? mode = null)
    {
        requestId ??= Guid.NewGuid().ToString("N");
        string Failure(string code, bool running = false, int? pid = null) => JsonSerializer.Serialize(new { success = false, requestId, code, workMayStillBeRunning = running, resourcesRetained = running && pid.HasValue && onLateCompletion is not null, workerPid = pid, state = code == "cleanup_unknown" ? "quarantined-cleanup-unknown" : running ? "quarantined-until-worker-exit" : "stopped-or-not-started" });
        if (!testWorker) { LongPath.RequireOfficeStage(input); LongPath.RequireOfficeStage(output); }
        if (!testWorker && (Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1" || Type.GetTypeFromProgID(kind == "excel" ? "Excel.Application" : "Word.Application") is null))
        {
            return Failure("backend_unavailable");
        }
        if (NativeQuarantined) return Failure("cleanup_unknown", true);
        cancellationToken.ThrowIfCancellationRequested();
        if (!await EnterLaneAsync(cancellationToken)) return Failure("native_busy");
        // Quarantine can change between the first check and acquiring the shared lane.
        if (NativeQuarantined) { Lane.Release(); return Failure("cleanup_unknown", true); }
        Process? process = null;
        if (!testWorker) NativeProgress.Report(mode == "convert" ? "Starting Office to convert a private copy" : "Starting Office for the PDF export");
        try
        {
            // Lifecycle fault tests (testWorker) use the fake worker of the verification host
            // that runs them; folira.exe itself has no fake legacy worker command.
            process = Process.Start(testWorker ? StartInfo(Environment.ProcessPath!, ["test-worker", input]) : StartInfo("office-worker", kind, input, output, range, renderPlan is null ? (mode ?? (encryptedFixture ? "encrypted-fixture" : benchmark ? "benchmark" : "render")) : "general", requestId, JsonSerializer.Serialize(renderPlan)))!;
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
                    if (!testWorker && (!doc.RootElement.TryGetProperty("requestId", out var echoed) || echoed.GetString() != requestId)) return Unknown();
                    if (!testWorker) Capabilities.Record(kind, success);
                    if (!testWorker && doc.RootElement.TryGetProperty("ownershipProven", out var ownership) && ownership.GetBoolean()
                        && doc.RootElement.GetProperty("ownedProcessExited").ValueKind != JsonValueKind.True)
                    {
                        // The worker ended but its owned application has not: keep the lane and
                        // source/artifact leases until that exact process exits, without killing it.
                        var identity = doc.RootElement.GetProperty("officeIdentity").Deserialize<OwnedIdentity>();
                        if (identity is null) return Unknown();
                        using var owned = identity.Open();
                        if (owned is not null) await owned.WaitForExitAsync();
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

    // Passed to Office when converting a file: a protected file then fails to open with an
    // error instead of showing a password prompt that nobody can answer.
    const string WrongPassword = "Folira never knows this password 7f3c";
    // Test fixtures only. Office refuses a password to modify longer than 15 characters.
    const string FixtureWritePassword = "Folira fixture7";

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
        OwnedIdentity? officeIdentity = null;
        Process? retainedOfficeProcess = null;
        bool success = false;
        string? error = null, errorCode = null;
        object? previousSecurity = null, previousVisible = null, previousAlerts = null, previousAsk = null, previousEvents = null;
        string? version = null;
        bool macrosDisabled = false, linksDisabled = false;
        bool? printLinkUpdatesDisabled = null, printFieldUpdatesDisabled = null;
        double openMs = 0, exportMs = 0;
        var readMs = new List<double>();
        long officePeak = 0, workerPeak = 0;
        object? observed = null;
        long nativeIdle = 0, nativePrivate = 0;
        int? sourcePageCount = null;
        dynamic? wordOptions = null;
        bool? previousUpdateLinks = null, previousPrintLinks = null, previousPrintFields = null;
        object? previousStaleFormat = null;
        object? previousCalculation = null, previousCalculateBeforeSave = null;
        dynamic? controller = null;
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
            if (args.Length is not (6 or 7))
                throw new ArgumentException("Worker expects kind,input,output,range");
            bool excel = args[0] == "excel";
            // Fixture modes save a synthetic .xlsx/.docx in the format of the output extension
            // (test-only); convert saves a legacy .xls/.xlsb/.doc copy as .xlsx/.docx for reading.
            bool fixture = args[4] is "encrypted-fixture" or "legacy-fixture" or "write-reserved-fixture";
            bool convert = args[4] == "convert";
            if ((fixture || convert) && File.Exists(args[2])) throw new IOException("Fixture or conversion output must be new");
            NativeRenderPlan? plan = args[4] == "general" ? JsonSerializer.Deserialize<NativeRenderPlan>(args[6]) ?? throw new ArgumentException("Missing render plan") : null;
            string input = Path.GetFullPath(args[1]);
            string inputExtension = Path.GetExtension(input).ToLowerInvariant();
            if (!(convert ? (excel ? inputExtension is ".xls" or ".xlsb" : inputExtension == ".doc") : inputExtension == (excel ? ".xlsx" : ".docx")))
                throw new ArgumentException("Only .xlsx/.docx accepted, or .xls/.xlsb/.doc to convert");
            string output = Path.GetFullPath(args[2]);
            string outputExtension = Path.GetExtension(output).ToLowerInvariant();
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
            retainedOfficeProcess = Process.GetProcessById((int)pid);
            _ = retainedOfficeProcess.SafeHandle;
            officeIdentity = OwnedIdentity.From(retainedOfficeProcess);
            version = (string)app.Version;
            previousSecurity ??= app.AutomationSecurity;
            // An application started through COM is hidden. Visible is set only if it is not: setting
            // it anyway (even to false) after reading the window handle made Excel take about a
            // minute to exit after Quit on a test machine, which delayed every conversion.
            if ((bool)app.Visible) previousVisible = true;
            previousAlerts = app.DisplayAlerts;
            if (excel) { previousAsk = app.AskToUpdateLinks; previousEvents = app.EnableEvents; }
            if (previousVisible is not null) app.Visible = false;
            app.AutomationSecurity = 3;
            macrosDisabled = (int)app.AutomationSecurity == 3; // msoAutomationSecurityForceDisable
            if (excel)
            {
                app.DisplayAlerts = false;
                app.AskToUpdateLinks = false;
                app.EnableEvents = false;
                linksDisabled = !(bool)app.AskToUpdateLinks;
                dynamic books = Keep((object)app.Workbooks);
                if (convert)
                {
                    // Manual calculation needs an open workbook. With it, Excel keeps the stored
                    // formula results of an older file instead of recalculating it on open or save.
                    controller = Keep((object)books.Add());
                    previousCalculation = app.Calculation; previousCalculateBeforeSave = app.CalculateBeforeSave;
                    app.Calculation = -4135; app.CalculateBeforeSave = false;
                }
                var opening = Stopwatch.StartNew();
                if (convert)
                {
                    // A deliberately wrong open password: a protected file raises an error instead
                    // of a password prompt. Notify false never waits for a locked file.
                    try { document = Keep((object)books.Open(input, UpdateLinks: 0, ReadOnly: true, Password: WrongPassword, IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false, CorruptLoad: 0)); }
                    catch (COMException) { throw new FoliraException("office_open_refused", "Excel refused to open the file", ""); }
                    // Excel names a workbook it had to repair "<name> [Repaired]"; a repaired copy is not read.
                    if (!string.Equals((string)document.Name, Path.GetFileName(input), StringComparison.OrdinalIgnoreCase)) throw new FoliraException("office_repaired", "Excel repaired the file", "");
                }
                else
                    document = Keep((object)books.Open(input, UpdateLinks: 0, ReadOnly: true, IgnoreReadOnlyRecommended: true, AddToMru: false));
                openMs = opening.Elapsed.TotalMilliseconds;
                if (convert)
                {
                    var saving = Stopwatch.StartNew();
                    document.SaveAs(output, FileFormat: 51, AddToMru: false);
                    exportMs = saving.Elapsed.TotalMilliseconds;
                }
                else if (fixture)
                {
                    // Synthetic test-only source; never open the encrypted result in Office.
                    int format = outputExtension switch { ".xls" => 56, ".xlsb" => 50, _ => 51 };
                    if (args[4] == "encrypted-fixture") document.SaveAs(output, FileFormat: format, Password: "Folira synthetic fixture only 2026");
                    else if (args[4] == "write-reserved-fixture") document.SaveAs(output, FileFormat: format, WriteResPassword: FixtureWritePassword);
                    else document.SaveAs(output, FileFormat: format);
                }
                else
                {
                    dynamic sheets = Keep((object)document.Worksheets);
                    dynamic sheet = Keep((object)(plan is null ? sheets[1] : sheets[plan.sheet!]));
                    if (plan is not null && (int)sheet.Visible != -1) throw new FoliraException("sheet_not_visible", "Hidden sheets cannot be printed without changing visibility.", "Choose a visible worksheet.");
                    if (plan is not null) NativeRenderSelection.Validate(args[3]);
                    else if (args[4] != "benchmark") Contract.Range(args[3]);
                    if (!Regex.IsMatch(args[3], @"^[A-Z]{1,3}[1-9][0-9]{0,6}:[A-Z]{1,3}[1-9][0-9]{0,6}$"))
                        throw new ArgumentException("Range must be a bounded A1:B10 rectangle");
                    dynamic range = Keep((object)sheet.Range[args[3]]);
                    if ((double)range.CountLarge > 10000)
                        throw new ArgumentException("Render limit 10000 cells");
                    object? isolatedValues = null;
                    if (plan is not null && NativeRenderSelection.Isolated(args[3]))
                    {
                        isolatedValues = range.Value2;
                        NativeRenderSelection.Isolate((object)app, (object)sheet, args[3], refs, ref previousStaleFormat);
                    }
                    for (int i = 0; i < (plan is null ? 5 : 0); i++)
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
                    if (plan is not null) { setup.PrintTitleRows = ""; setup.PrintTitleColumns = ""; sheet.ResetAllPageBreaks(); }
                    setup.Zoom = false;
                    setup.FitToPagesWide = 1;
                    setup.FitToPagesTall = 1;
                    if (plan is not null)
                    {
                        // Too tall for one page at Excel's 10% minimum zoom: keep one page
                        // wide and paginate down instead of overflowing at minimum scale.
                        // If Excel cannot report pages, keep the previous fit-to-one-page setup.
                        try
                        {
                            dynamic pages = Keep((object)setup.Pages);
                            if ((int)pages.Count > 1) setup.FitToPagesTall = false;
                        }
                        catch (COMException) { }
                    }
                    var exporting = Stopwatch.StartNew();
                    if (plan is null) sheet.ExportAsFixedFormat(0, output, 0, true, false, 1, 1, false);
                    else sheet.ExportAsFixedFormat(0, output, 0, true, false);
                    exportMs = exporting.Elapsed.TotalMilliseconds;
                    if (isolatedValues is not null && !NativeRenderSelection.SameValues(isolatedValues, (object)range.Value2))
                        throw new FoliraException("isolation_changed_values", "Selection values changed while isolating a deep selection; no preview is returned.", "Render a selection that starts within the first 200 rows.");
                }
            }
            else
            {
                app.DisplayAlerts = 0;
                wordOptions = Keep((object)app.Options);
                previousUpdateLinks = (bool)wordOptions.UpdateLinksAtOpen;
                wordOptions.UpdateLinksAtOpen = false;
                if (plan is not null)
                {
                    previousPrintLinks = (bool)wordOptions.UpdateLinksAtPrint; previousPrintFields = (bool)wordOptions.UpdateFieldsAtPrint;
                    wordOptions.UpdateLinksAtPrint = false; wordOptions.UpdateFieldsAtPrint = false;
                    printLinkUpdatesDisabled = !(bool)wordOptions.UpdateLinksAtPrint; printFieldUpdatesDisabled = !(bool)wordOptions.UpdateFieldsAtPrint;
                }
                linksDisabled = !(bool)wordOptions.UpdateLinksAtOpen;
                dynamic documents = Keep((object)app.Documents);
                var opening = Stopwatch.StartNew();
                if (convert)
                {
                    // Wrong passwords turn a protection prompt into an error; no repair is attempted.
                    try { document = Keep((object)documents.Open(input, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, PasswordDocument: WrongPassword, PasswordTemplate: WrongPassword, Revert: false, Visible: false, OpenAndRepair: false, NoEncodingDialog: true)); }
                    catch (COMException) { throw new FoliraException("office_open_refused", "Word refused to open the file", ""); }
                }
                else
                    document = Keep((object)documents.Open(input, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false, OpenAndRepair: false, NoEncodingDialog: true));
                openMs = opening.Elapsed.TotalMilliseconds;
                if (convert)
                {
                    var saving = Stopwatch.StartNew();
                    // A .doc opens in compatibility mode, which would save its pictures as VML that
                    // the .docx reader does not extract; converting the in-memory copy to the current
                    // mode saves them as DrawingML. Text and structure are unchanged; on failure the
                    // copy is saved as it is and its pictures stay unsupported.
                    try { document.Convert(); } catch (COMException) { }
                    document.SaveAs2(output, FileFormat: 12, AddToRecentFiles: false);
                    exportMs = saving.Elapsed.TotalMilliseconds;
                }
                else if (fixture)
                {
                    // SaveAs2 open-password encryption, rather than editing restrictions.
                    int format = outputExtension == ".doc" ? 0 : 12;
                    if (args[4] == "encrypted-fixture") document.SaveAs2(output, FileFormat: format, Password: "Folira synthetic fixture only 2026", AddToRecentFiles: false);
                    else if (args[4] == "write-reserved-fixture") document.SaveAs2(output, FileFormat: format, WritePassword: FixtureWritePassword, AddToRecentFiles: false);
                    else document.SaveAs2(output, FileFormat: format, AddToRecentFiles: false);
                }
                else
                {
                    sourcePageCount = (int)document.ComputeStatistics(2);
                    var exporting = Stopwatch.StartNew();
                    document.ExportAsFixedFormat(output, 17, false, 0, plan is null ? 3 : 0, 1, 1, 0, true, true, 0, true, true, false);
                    exportMs = exporting.Elapsed.TotalMilliseconds;
                }
            }

            if (!File.Exists(output) || new FileInfo(output).Length == 0)
                throw new IOException("Office returned no output file");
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
            errorCode = e is FoliraException f ? f.Code : "native_failed";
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
                    if (previousPrintLinks.HasValue) wordOptions.UpdateLinksAtPrint = previousPrintLinks.Value;
                    if (previousPrintFields.HasValue) wordOptions.UpdateFieldsAtPrint = previousPrintFields.Value;
                }
                catch (Exception)
                {
                    success = false;
                    error = "Restore Word link option failed";
                }

            // The conversion controller workbook is closed unsaved while alerts are still off;
            // left open, Quit would ask to save it once alerts are restored.
            if (controller is not null)
                try
                {
                    if (previousCalculation is not null) { app!.Calculation = previousCalculation; app.CalculateBeforeSave = previousCalculateBeforeSave; }
                    controller.Close(false);
                }
                catch
                {
                    success = false; error = "Close conversion controller failed";
                    try { controller.Saved = true; } catch { }
                }

            if (app is not null && previousSecurity is not null)
                try
                {
                    app.AutomationSecurity = previousSecurity;
                    if (previousVisible is not null) app.Visible = previousVisible;
                    if (previousAlerts is not null) app.DisplayAlerts = previousAlerts;
                    if (previousAsk is not null) app.AskToUpdateLinks = previousAsk;
                    if (previousEvents is not null) app.EnableEvents = previousEvents;
                    if (previousStaleFormat is not null) NativeRenderSelection.RestoreStaleFormatting((object)app, previousStaleFormat);
                }
                catch { success = false; error = "Restore Office settings failed"; }

            // Quit only an application whose process did not exist before activation.
            if (app is not null && officeIdentity is not null)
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
        if (officeIdentity is not null)
            try
            {
                exited = retainedOfficeProcess!.WaitForExit(10000);
            }
            catch (ArgumentException)
            {
                exited = true;
            }

        retainedOfficeProcess?.Dispose();
        if (exited != true)
        {
            success = false;
            error ??= "Owned Office process exit was not confirmed; cleanup incomplete";
        }

        Console.WriteLine(JsonSerializer.Serialize(new { success, requestId = args.Length > 5 ? args[5] : null, workMayStillBeRunning = false, activation = success ? "tested" : "failed", application = args.FirstOrDefault(), version, officePid = pid, officeIdentity, code = errorCode, ownershipProven = officeIdentity is not null, ownedProcessExited = exited, elapsedMs = clock.Elapsed.TotalMilliseconds, apartment = Thread.CurrentThread.GetApartmentState().ToString(), macrosDisabled, externalLinkUpdatesDisabled = linksDisabled, printLinkUpdatesDisabled, printFieldUpdatesDisabled, openMs, repeatedReadMs = readMs, exportMs, officePeakWorkingSetBytes = officePeak, workerPeakWorkingSetBytes = workerPeak, officeIdleWorkingSetBytes = nativeIdle, officePrivateBytes = nativePrivate, observedValues = observed, sourcePageCount, clipboard = "never accessed", error }));
        return success && exited == true ? 0 : 1;
    }
}
