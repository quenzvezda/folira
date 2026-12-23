using System.Globalization;
using System.Text.Json.Nodes;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace Folira;

public static partial class NativeExcelWorker
{
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint pid);
    static readonly JsonSerializerOptions compact = new();
    static string? activeCommandId;
    static void Reply(object value) { var node = JsonSerializer.SerializeToNode(value, compact)!.AsObject(); if (activeCommandId is not null) node["commandId"] = activeCommandId; string json = node.ToJsonString(); if (System.Text.Encoding.UTF8.GetByteCount(json) > NativeReadLimits.MaxWorkerLineBytes) json = JsonSerializer.Serialize(new { success = false, code = "output_limit", commandId = activeCommandId }); Console.WriteLine(json); Console.Out.Flush(); }
    public static int Run(string[] args)
    {
        int result = 1;
        var thread = new Thread(() => result = Execute(args));
        thread.SetApartmentState(ApartmentState.STA); thread.Start(); thread.Join(); return result;
    }
    static int Execute(string[] args)
    {
        int parentPid = int.Parse(args[0]); long parentStarted = long.Parse(args[1]); string mode = args[2];
        OwnedIdentity? identity = null;
        bool done = false;
        var watch = new Thread(() =>
        {
            while (!Volatile.Read(ref done))
            {
                bool alive;
                try { using var p = Process.GetProcessById(parentPid); alive = !p.HasExited && p.StartTime.ToUniversalTime().Ticks == parentStarted; }
                catch { alive = false; }
                if (!alive)
                {
                    try { if (identity is not null && identity.Pid != Environment.ProcessId) identity.Stop(); } catch { }
                    Environment.Exit(71); // Own worker only; no unknown Office process is targeted.
                }
                Thread.Sleep(200);
            }
        })
        { IsBackground = true };
        watch.Start();
        if (mode != "real")
        {
            try { return Fake(mode, ref identity); }
            finally { Volatile.Write(ref done, true); }
        }
        dynamic? app = null, controller = null;
        var books = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        var refs = new List<object>();
        object? visible = null, security = null, alerts = null, events = null, ask = null, calculation = null, calculateBeforeSave = null;
        bool owned = false, clean = true, stopped = false;
        Thread? exit = null;
        T Keep<T>(T value) where T : class { refs.Add(value); return value; }
        void ReleaseRequest(int keep = 0)
        {
            for (int i = refs.Count - 1; i >= keep; i--) Release(refs[i]);
            refs.RemoveRange(keep, refs.Count - keep);
        }
        try
        {
            var started = DateTime.UtcNow;
            var wasRunning = OwnedIdentity.Running("EXCEL");
            app = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!);
            GetWindowThreadProcessId(new IntPtr((int)app!.Hwnd), out uint pid);
            using var process = Process.GetProcessById((int)pid);
            var candidate = OwnedIdentity.From(process);
            if (candidate.StartedUtcTicks < started.AddSeconds(-2).Ticks || wasRunning(candidate) || !Path.GetFileName(candidate.Executable).Equals("EXCEL.EXE", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("Cannot prove private Excel ownership");
            owned = true;
            identity = candidate; // Only a proven new process is visible to the watchdog.
            security = app.AutomationSecurity; alerts = app.DisplayAlerts; events = app.EnableEvents; ask = app.AskToUpdateLinks;
            app.AutomationSecurity = 3; app.DisplayAlerts = false; app.EnableEvents = false; app.AskToUpdateLinks = false;
            // Excel started through COM is hidden; Visible is set only if it is not (see Office.Execute:
            // setting it after reading Hwnd made Excel take about a minute to exit after Quit).
            if ((bool)app.Visible) { visible = true; app.Visible = false; }
            // One empty controller keeps manual calculation established before any source
            // opens. Cache bound: two source workbooks plus this empty control workbook.
            dynamic workbooks = Keep((object)app.Workbooks);
            controller = workbooks.Add();
            calculation = app.Calculation; calculateBeforeSave = app.CalculateBeforeSave;
            app.Calculation = -4135; app.CalculateBeforeSave = false;
            ReleaseRequest();
            Reply(new { ready = true, identity, macrosDisabled = (int)app.AutomationSecurity == 3, externalLinkUpdatesDisabled = !(bool)app.AskToUpdateLinks, manualCalculation = (int)app.Calculation == -4135 });
            string? line;
            while ((line = Console.ReadLine()) is not null)
            {
                if (line.Length > 16000) throw new InvalidDataException();
                using var command = JsonDocument.Parse(line);
                var request = command.RootElement;
                activeCommandId = request.GetProperty("commandId").GetString();
                string operation = request.GetProperty("operation").GetString()!;
                if (operation == "close") break;
                string path = request.GetProperty("path").GetString()!;
                string stage = "open";
                try
                {
                    if (operation == "evict")
                    {
                        if (books.Remove(path, out var existing)) { ((dynamic)existing).Close(false); Release(existing); }
                        Reply(new { success = true }); continue;
                    }
                    if (operation == "restructure")
                    {
                        Reply(Restructure((object)app, path, request, books, identity!, ref stage));
                        continue;
                    }
                    bool recalc = operation == "recalculate";
                    var clock = Stopwatch.StartNew(); bool reused = books.TryGetValue(path, out object? book);
                    if (!reused)
                    {
                        if (books.Count >= 2) throw new InvalidOperationException("Workbook limit");
                        dynamic collection = Keep((object)app.Workbooks);
                        book = collection.Open(path, UpdateLinks: 0, ReadOnly: !recalc, IgnoreReadOnlyRecommended: true, AddToMru: false, Notify: false, CorruptLoad: 0);
                        books.Add(path, book!);
                    }
                    double openMs = clock.Elapsed.TotalMilliseconds;
                    dynamic workbook = book!;
                    if (recalc)
                    {
                        stage = "calculate";
                        app.CalculateFullRebuild();
                        int state = (int)app.CalculationState;
                        var waiting = Stopwatch.StartNew();
                        while (state != 0 && waiting.Elapsed < TimeSpan.FromSeconds(10)) { Thread.Sleep(50); state = (int)app.CalculationState; }
                        if (state != 0) throw new InvalidOperationException("Calculation did not finish");
                    }
                    dynamic sheets = Keep((object)workbook.Worksheets);
                    dynamic sheet = Keep((object)sheets[request.GetProperty("sheet").GetString()!]);
                    string address = request.GetProperty("range").GetString()!;
                    var rectangle = ReadingPackage.Rectangle(address);
                    bool appearance = request.GetProperty("appearance").GetBoolean();
                    bool numberFormatHints = request.GetProperty("numberFormatHints").GetBoolean();
                    stage = "read";
                    if (appearance) sheet.Activate();
                    string sheetName = (string)sheet.Name;
                    dynamic selection = Keep((object)sheet.Range[address]);
                    int height = rectangle.R2 - rectangle.R1 + 1;
                    int width = rectangle.C2 - rectangle.C1 + 1;
                    object? values = selection.Value2;
                    string? uniformNumberFormat = numberFormatHints ? selection.NumberFormat as string : null;
                    bool date1904 = numberFormatHints && (bool)workbook.Date1904;
                    bool? hasFormula = selection.HasFormula is bool flag ? flag : null;
                    object? formulas = hasFormula == false ? null : selection.Formula;
                    bool bulk = HasRangeShape(values, height, width) &&
                        (hasFormula == false || HasRangeShape(formulas, height, width));
                    dynamic functions = Keep((object)app.WorksheetFunction);
                    int retained = refs.Count;
                    var items = new List<object>(height * width);
                    for (int row = rectangle.R1; row <= rectangle.R2; row++)
                        for (int col = rectangle.C1; col <= rectangle.C2; col++)
                        {
                            string a = ReadingPackage.Column(col) + row;
                            int r = row - rectangle.R1, c = col - rectangle.C1;
                            object? value = bulk ? RangeValue(values, r, c) : null;
                            object? formula = bulk ? RangeValue(formulas, r, c) : null;
                            // A mixed Formula array also contains constants, including literal text beginning with '='.
                            bool checkFormula = !bulk || hasFormula is null && formula is string text && text.StartsWith('=') ||
                                hasFormula == true && formula is not string;
                            // COM can marshal VT_ERROR as an integer. Ask Excel only for ambiguous values.
                            bool checkError = !bulk || value is int or ErrorWrapper;
                            if (bulk && hasFormula is null && !checkFormula) formula = null;
                            bool isError = false;
                            string? numberFormat = uniformNumberFormat;
                            object? display = null;
                            string? errorText = null;
                            if (appearance || checkFormula || checkError || numberFormatHints && numberFormat is null && value is double)
                            {
                                dynamic cell = Keep((object)sheet.Range[a]);
                                if (!bulk) value = cell.Value2;
                                if (checkFormula) formula = (bool)cell.HasFormula ? cell.Formula : null;
                                if (checkError) isError = (bool)functions.IsError(cell);
                                if (numberFormatHints && numberFormat is null && !isError && value is double)
                                    numberFormat = cell.NumberFormat as string;
                                if (isError || appearance) errorText = (string)cell.Text;
                                if (appearance)
                                {
                                    dynamic format = Keep((object)cell.DisplayFormat);
                                    dynamic fill = Keep((object)format.Interior), font = Keep((object)format.Font);
                                    bool merged = (bool)cell.MergeCells;
                                    string mergeArea = a;
                                    if (merged)
                                    {
                                        dynamic merge = Keep((object)cell.MergeArea);
                                        mergeArea = (string)merge.Address[false, false];
                                    }
                                    display = new { text = errorText, numberFormat = (string)format.NumberFormat, fillColor = FillRgb((object)fill.Pattern, (object)fill.Color), fontColor = Rgb((object)font.Color), bold = (object)font.Bold, wrapText = (object)cell.WrapText, merged, mergeArea, columnWidth = (object)cell.ColumnWidth, rowHeight = (object)cell.RowHeight };
                                }
                                ReleaseRequest(retained);
                            }
                            var item = new { sheet = sheetName, address = a, nativeValue = isError ? new { error = errorText } : Scalar(value), nativeValueType = isError ? "error" : value is null ? "blank" : value is bool ? "boolean" : value is string ? "text" : "number", formula, semantics = recalc ? "fresh internal calculation" : "native in-memory value; manual calculation, not guaranteed stored cache", display };
                            if (numberFormatHints && !isError && value is double number)
                            {
                                var (interpretation, status) = WorkbookReader.Interpret(number.ToString("R", CultureInfo.InvariantCulture), numberFormat, date1904);
                                var withHint = JsonSerializer.SerializeToNode(item)!.AsObject();
                                withHint["numberFormatHint"] = JsonSerializer.SerializeToNode(new { code = numberFormat, dateSystem = date1904 ? "1904" : "1900", interpretation, status });
                                items.Add(withHint);
                            }
                            else items.Add(item);
                        }
                    object? view = null;
                    if (appearance)
                    {
                        dynamic windows = Keep((object)workbook.Windows), window = Keep((object)windows[1]);
                        // Display properties belong to the requested sheet. Activate only the
                        // private hidden workbook; no user application is attached.
                        sheet.Activate();
                        view = new { sheetVisibility = (int)sheet.Visible, displayGridlines = (bool)window.DisplayGridlines, displayHeadings = (bool)window.DisplayHeadings, zoom = (object)window.Zoom, freezePanes = (bool)window.FreezePanes, splitRow = (double)window.SplitRow, splitColumn = (double)window.SplitColumn, displayRightToLeft = (bool)window.DisplayRightToLeft };
                    }
                    var errors = new List<object>(); int errorCount = 0;
                    if (recalc)
                    {
                        stage = "scan-errors";
                        int count = (int)sheets.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            dynamic ws = Keep((object)sheets[i]);
                            dynamic all = Keep((object)ws.Cells);
                            dynamic? errorCells = null;
                            try { errorCells = Keep((object)all.SpecialCells(-4123, 16)); }
                            catch (COMException e) when (e.HResult == unchecked((int)0x800A03EC)) { }
                            if (errorCells is null) continue;
                            double total = (double)errorCells.CountLarge;
                            if (total > int.MaxValue - errorCount) throw new InvalidDataException("Error count bound");
                            errorCount += (int)total;
                            dynamic areas = Keep((object)errorCells.Areas);
                            for (int a = 1; a <= (int)areas.Count && errors.Count < 200; a++)
                            {
                                dynamic area = Keep((object)areas[a]);
                                dynamic cells = Keep((object)area.Cells);
                                int take = Math.Min(200 - errors.Count, (int)(double)cells.CountLarge);
                                for (int n = 1; n <= take; n++)
                                {
                                    dynamic c = Keep((object)cells.Item[n]);
                                    errors.Add(new { sheet = (string)ws.Name, address = (string)c.Address[false, false], error = (string)c.Text, formula = (string)c.Formula });
                                }
                            }
                        }
                        stage = "save";
                        try { app.Calculation = request.GetProperty("saveCalculation").GetInt32(); workbook.Save(); }
                        finally { app.Calculation = -4135; }
                    }
                    stage = "result";
                    using var native = identity.Open(); using var self = Process.GetCurrentProcess();
                    var result = new { success = true, items, view, formulaErrors = errors, formulaErrorCount = errorCount, formulaErrorsTruncated = errorCount > errors.Count, reused, openMs, elapsedMs = clock.Elapsed.TotalMilliseconds, officeIdentity = identity, officeWorkingSetBytes = native?.WorkingSet64, officePeakWorkingSetBytes = native?.PeakWorkingSet64, workerWorkingSetBytes = self.WorkingSet64, macrosDisabled = (int)app.AutomationSecurity == 3, externalLinkUpdatesDisabled = !(bool)app.AskToUpdateLinks, manualCalculation = (int)app.Calculation == -4135, calculation = recalc ? "CalculateFullRebuild completed; no refresh or link update" : appearance ? "no explicit recalculation; DisplayFormat is observed native state" : "no explicit recalculation" };
                    ReleaseRequest();
                    if (recalc) { workbook.Close(false); books.Remove(path); Release(book!); }
                    Reply(result);
                }
                catch (Exception e)
                {
                    string code = e is COMException ce && (ce.HResult == unchecked((int)0x80010001) || ce.HResult == unchecked((int)0x8001010A)) ? "office_busy" : "native_failed";
                    Reply(new { success = false, code, stage, hresult = e.HResult });
                    break; // Failed workers are never reused; coordinator performs recovery.
                }
                finally { ReleaseRequest(); }
            }
        }
        catch { Reply(new { ready = false, success = false, code = "activation_failed" }); clean = false; }
        finally
        {
            ReleaseRequest();
            foreach (var book in books.Values) { try { ((dynamic)book).Close(false); } catch { clean = false; } Release(book); }

            if (owned && app is not null)
            {
                try
                {
                    if (calculation is not null) app.Calculation = calculation;
                    if (calculateBeforeSave is not null) app.CalculateBeforeSave = calculateBeforeSave;
                    if (visible is not null) app.Visible = visible;
                    if (security is not null) app.AutomationSecurity = security;
                    if (alerts is not null) app.DisplayAlerts = alerts;
                    if (events is not null) app.EnableEvents = events;
                    if (ask is not null) app.AskToUpdateLinks = ask;
                }
                catch { clean = false; }
                if (controller is not null) { try { controller.Close(false); } catch { clean = false; } Release((object)controller); }
                try { app.Quit(); } catch { clean = false; }
                if (clean && identity is not null) (exit = new Thread(() => stopped = StopLingering(identity)) { IsBackground = true }).Start();
            }
            if (app is not null) Release((object)app);
            // Release queued COM wrappers on their owning STA before waiting for Excel.
            GC.Collect();
            Marshal.CleanupUnusedObjectsInCurrentContext();
            if (owned && identity is not null)
            {
                exit?.Join();
                using var p = identity.Open();
                if (p is not null && !p.WaitForExit(5000)) clean = false;
            }
            Volatile.Write(ref done, true);
        }
        Reply(new { success = clean, code = !clean ? "cleanup_failed" : stopped ? "stopped_after_quit" : "closed" });
        return clean ? 0 : 1;
    }
    // Excel normally exits a few seconds after Quit, but now and then only after a minute, and the
    // release of the last COM reference blocks until it does. Its workbooks are closed, its settings
    // restored and Quit accepted by then, so nothing is lost by stopping the owned process; that
    // also ends the blocked release. Runs beside the STA thread and touches no COM object.
    static bool StopLingering(OwnedIdentity identity)
    {
        try
        {
            using var p = identity.Open();
            return p is not null && !p.WaitForExit(ExitWaitMs) && identity.Stop();
        }
        catch { return false; } // the caller checks the exit itself
    }
    const int ExitWaitMs = 10_000;
    static bool HasRangeShape(object? value, int rows, int columns)
        => value is Array array ? array.Rank == 2 && array.GetLength(0) == rows && array.GetLength(1) == columns : rows == 1 && columns == 1;

    static object? RangeValue(object? value, int row, int column)
        => value is Array array ? array.GetValue(row + array.GetLowerBound(0), column + array.GetLowerBound(1)) : value;

    // Office colours are integers with red in the low byte; reads show RRGGBB, as the direct tools do.
    // null: no single colour, for example a cell with text in several colours.
    static string? Rgb(object? color)
        => color is double or int ? Convert.ToInt32(color, CultureInfo.InvariantCulture) is var n and >= 0 ? FormattableString.Invariant($"{n & 255:X2}{n >> 8 & 255:X2}{n >> 16 & 255:X2}") : null : null;
    // A cell without a fill reports white with pattern xlNone (-4142).
    static string? FillRgb(object? pattern, object? color)
        => Rgb(color) is "FFFFFF" && pattern is double or int && Convert.ToInt32(pattern, CultureInfo.InvariantCulture) == -4142 ? null : Rgb(color);
    static object? Scalar(object? value) => value is ErrorWrapper e ? new { errorCode = e.ErrorCode } : value;
    static void Release(object value) { if (Marshal.IsComObject(value)) try { Marshal.FinalReleaseComObject(value); } catch { } }
    static int Fake(string mode, ref OwnedIdentity? identity)
    {
        using var self = Process.GetCurrentProcess(); identity = OwnedIdentity.From(self);
        if (mode == "mismatch") identity = identity with { StartedUtcTicks = identity.StartedUtcTicks + 1 };
        Reply(new { ready = true, identity });
        while (Console.ReadLine() is string line)
        {
            using var d = JsonDocument.Parse(line);
            activeCommandId = mode == "wrong-id" ? "foreign-command" : d.RootElement.GetProperty("commandId").GetString();
            if (d.RootElement.GetProperty("operation").GetString() == "close") { Reply(new { success = true, code = mode == "linger" ? "stopped_after_quit" : "closed" }); return 0; }
            if (mode is "timeout" or "modal") Thread.Sleep(30000);
            if (mode == "crash") return 23;
            if (mode == "busy") { Reply(new { success = false, code = "office_busy" }); continue; }
            Reply(new { success = true, items = Array.Empty<object>() });
        }
        return 0;
    }
}
