using System.Diagnostics;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class NativeVerification
{
    static void Check(bool test, string name) { if (!test) { Console.WriteLine("FAIL " + name); throw new InvalidOperationException("FAIL " + name); } Console.WriteLine("PASS " + name); }
    // The timeout of a call includes starting the worker. One that expires before the worker has
    // identified itself quarantines the native tools, rightly, so it must outlast a start on a busy
    // machine; the fake worker then hangs for 30 seconds.
    internal static readonly TimeSpan FaultTimeout = TimeSpan.FromSeconds(5);
    // Settings restored and Quit accepted. How fast Excel then exits is up to Excel; one that lingers
    // is stopped, which the state reports apart from a cleanup that failed ("recovered").
    internal static bool CleanClose(JsonElement state) => state.GetProperty("lastCleanup").GetString() is "graceful" or "stopped_after_quit";
    static JsonElement Json(object data) => JsonSerializer.SerializeToElement(data);
    static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    static void Put(ZipArchive z, string name, string xml)
    {
        z.GetEntry(name)?.Delete(); using var w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false)); w.Write(xml);
    }
    public static void FixtureForNative(string root)
    {
        Fixture.Create(root, 20);
        using var z = ZipFile.Open(Path.Combine(root, "synthetic.xlsx"), ZipArchiveMode.Update);
        const string s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Put(z, "xl/workbook.xml", $"<workbook xmlns='{s}' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><bookViews><workbookView/></bookViews><sheets><sheet name='Data' sheetId='1' r:id='rId1'/></sheets><calcPr calcId='191029' calcMode='manual' fullCalcOnLoad='0'/></workbook>");
        Put(z, "xl/worksheets/sheet1.xml", $"<worksheet xmlns='{s}'><sheetViews><sheetView workbookViewId='0' showGridLines='0' zoomScale='85'><pane xSplit='1' ySplit='1' topLeftCell='B2' activePane='bottomRight' state='frozen'/></sheetView></sheetViews><cols><col min='1' max='6' width='22' customWidth='1'/></cols><sheetData><row r='1'><c r='A1' t='inlineStr'><is><t>Synthetic</t></is></c><c r='E1' t='inlineStr'><is><t>Merged</t></is></c></row><row r='2'><c r='A2' s='1'><v>1234.5</v></c><c r='B2'><v>3</v></c><c r='C2'><f>1/0</f><v>0</v></c><c r='D2'><f>B2*2</f><v>999</v></c><c r='E2' s='2'><v>1462</v></c></row><row r='3'><c r='A3' t='inlineStr'><is><t>=literal</t></is></c><c r='B3' t='b'><v>0</v></c><c r='C3' t='e'><v>#N/A</v></c><c r='E3'><v>-2146826281</v></c><c r='F3'><f>1+&quot;bad&quot;</f><v>0</v></c></row><row r='4'><c r='G4'><f>NA()</f><v>0</v></c></row></sheetData><mergeCells count='1'><mergeCell ref='E1:F1'/></mergeCells><conditionalFormatting sqref='D2'><cfRule type='cellIs' dxfId='0' priority='1' operator='greaterThan'><formula>0</formula></cfRule></conditionalFormatting></worksheet>");
        Put(z, "xl/styles.xml", $"<styleSheet xmlns='{s}'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts><fills count='2'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill></fills><borders count='1'><border/></borders><cellStyleXfs count='1'><xf numFmtId='0'/></cellStyleXfs><cellXfs count='3'><xf numFmtId='0' fontId='0' fillId='0' borderId='0' xfId='0'/><xf numFmtId='4' fontId='0' fillId='0' borderId='0' xfId='0' applyNumberFormat='1'/><xf numFmtId='14' fontId='0' fillId='0' borderId='0' xfId='0' applyNumberFormat='1'/></cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles><dxfs count='1'><dxf><fill><patternFill patternType='solid'><bgColor rgb='FFFF0000'/></patternFill></fill></dxf></dxfs></styleSheet>");
        Put(z, "xl/_rels/workbook.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/><Relationship Id='style' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles' Target='styles.xml'/></Relationships>");
        string ct; using (var r = new StreamReader(z.GetEntry("[Content_Types].xml")!.Open())) ct = r.ReadToEnd();
        Put(z, "[Content_Types].xml", ct.Replace("</Types>", "<Override PartName='/xl/styles.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'/></Types>"));
    }
    static async Task Failure(Func<Task<object>> call, string code, string label)
    {
        try { await call(); throw new InvalidOperationException("Expected " + code); }
        catch (FoliraException e) { Check(e.Code == code, label + " (" + e.Code + ")"); }
    }
    public static async Task Harness(string path)
    {
        var policy = new FilePolicy([Path.GetDirectoryName(path)!]);
        using var n = new NativeExcel(policy, fake: "ok");
        await n.ReadAsync(Path.Combine(Path.GetDirectoryName(path)!, "synthetic.xlsx"), "Data", "A1", false, null);
        // Report the worker PID and this process's snapshot directories; the test kills this
        // process, so only the test can remove the snapshot it deliberately orphans.
        File.WriteAllLines(path + ".tmp", [n.WorkerPid.ToString()!, .. policy.InternalDirectories]);
        File.Move(path + ".tmp", path);
        await Task.Delay(30000);
    }
    public static async Task BenchmarkAsync(string directory)
    {
        Fixture.Create(directory, 100000);
        string source = Path.Combine(directory, "synthetic.xlsx"); string hash = Hash(source);
        var samples = new List<object>(); var policy = new FilePolicy([directory]);
        using var parent = Process.GetCurrentProcess();
        long idleBefore = parent.WorkingSet64;
        using (var n = new NativeExcel(policy))
        {
            for (int i = 0; i < 6; i++)
            {
                var clock = Stopwatch.StartNew();
                var result = Json(await n.ReadAsync(source, "Data", "A99990:L99999", false, null));
                samples.Add(new { call = i, totalMs = clock.Elapsed.TotalMilliseconds, native = result.GetProperty("native"), cache = result.GetProperty("cache") });
            }
            var identity = Json(samples[0]).GetProperty("native").GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
            var closed = Json(await n.CloseAsync());
            Check(identity.Exited() && CleanClose(closed), "large repeated-read benchmark owned cleanup");
        }
        parent.Refresh();
        Check(Hash(source) == hash, "large benchmark source unchanged");
        await File.WriteAllTextAsync(Path.Combine(directory, "m3-performance.json"), JsonSerializer.Serialize(new { fixtureSha256 = hash, rows = 100000, columns = 12, selectedRange = "Data!A99990:L99999", fileBytes = new FileInfo(source).Length, parentIdleBeforeBytes = idleBefore, parentWorkingSetAfterBytes = parent.WorkingSet64, parentPeakWorkingSetBytes = parent.PeakWorkingSet64, samples }, Program.Json));
    }
    static async Task ExtraRealTests(FilePolicy policy, string root, string source, List<object> evidence, bool skipLongIdle)
    {
        string auto = Path.Combine(root, "automatic.xlsx"); File.Copy(source, auto);
        using (var z = ZipFile.Open(auto, ZipArchiveMode.Update))
        {
            string xml; using (var r = new StreamReader(z.GetEntry("xl/workbook.xml")!.Open())) xml = r.ReadToEnd();
            Put(z, "xl/workbook.xml", xml.Replace("calcMode='manual'", "calcMode='auto'"));
        }
        using (var n = new NativeExcel(policy))
        {
            string output = Path.Combine(root, "automatic-recalculated.xlsx");
            evidence.Add(await n.ReadAsync(auto, "Data", "C2:D2", false, null, outputPath: output));
            using var z = ReadingPackage.Open(output);
            string? mode = (string?)ReadingPackage.Load(z, "xl/workbook.xml").Root?.Element(ReadingPackage.S + "calcPr")?.Attribute("calcMode");
            Check(mode is null or "auto", "automatic calculation mode preserved in output");
            string many = Path.Combine(root, "many-errors.xlsx"); File.Copy(source, many);
            using (var zz = ZipFile.Open(many, ZipArchiveMode.Update))
            {
                string xml; using (var r = new StreamReader(zz.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = r.ReadToEnd();
                string rows = string.Concat(Enumerable.Range(10, 205).Select(r => $"<row r='{r}'><c r='A{r}'><f>1/0</f><v>0</v></c></row>"));
                Put(zz, "xl/worksheets/sheet1.xml", xml.Replace("</sheetData>", rows + "</sheetData>"));
            }
            var report = Json(await n.ReadAsync(many, "Data", "A10", false, null, outputPath: Path.Combine(root, "many-errors-recalculated.xlsx")));
            Check(report.GetProperty("native").GetProperty("formulaErrorCount").GetInt32() == 208 && report.GetProperty("native").GetProperty("formulaErrors").GetArrayLength() == 200 && report.GetProperty("native").GetProperty("formulaErrorsTruncated").GetBoolean(), "formula error scan count and explicit 200-location truncation");
            evidence.Add(report);
            string connections = Path.Combine(root, "connections.xlsx"); File.Copy(source, connections);
            using (var zip = ZipFile.Open(connections, ZipArchiveMode.Update)) Put(zip, "xl/connections.xml", "<connections xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'/>");
            await Failure(() => n.ReadAsync(connections, "Data", "A1", false, null), "unsupported_native_content", "refresh-on-open connection package refused before native open");
        }
        if (skipLongIdle) { Console.WriteLine("SKIP repeated default idle measurement (--skip-long-idle)"); return; }
        // Actual configured default deadline, measured from completed work; no render.
        using (var n = new NativeExcel(policy))
        {
            var result = Json(await n.ReadAsync(source, "Data", "A1", false, null));
            var id = result.GetProperty("native").GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
            var clock = Stopwatch.StartNew();
            while (n.WorkerPid is not null && clock.Elapsed < TimeSpan.FromSeconds(45)) await Task.Delay(250);
            Check(id.Exited() && n.WorkerPid is null && CleanClose(Json(n.State)), "actual 30-second Excel idle shutdown/cleanup");
            evidence.Add(new { idleCleanupMs = clock.Elapsed.TotalMilliseconds, state = n.State });
        }
    }
    public static async Task RunAsync(string directory, bool real, bool skipBenchmark = false, bool skipLongIdle = false)
    {
        Directory.CreateDirectory(directory); string root = Path.Combine(directory, "fixtures"); FixtureForNative(root);
        var policy = new FilePolicy([root]); string source = Path.Combine(root, "synthetic.xlsx"); string original = Hash(source);
        foreach (string mode in new[] { "busy", "crash", "wrong-id", "timeout", "modal", "mismatch" })
        {
            using var n = new NativeExcel(policy, timeout: mode is "timeout" or "modal" ? FaultTimeout : TimeSpan.FromSeconds(30), fake: mode);
            string code = mode == "busy" ? "office_busy" : mode is "crash" or "wrong-id" ? "worker_protocol_failed" : mode == "mismatch" ? "ownership_mismatch" : "native_timeout";
            Task<object> pending = n.ReadAsync(source, "Data", "A1", false, null);
            if (mode == "timeout") await Failure(() => n.ReadAsync(source, "Data", "A1", false, null), "native_busy", "no overlap during timed out work");
            await Failure(() => pending, code, "controlled " + mode + " recovery");
            Check(n.WorkerPid is null, mode + " worker discarded");
            Check(!policy.InternalDirectories.ToArray().Any(), mode + " snapshot cleanup");
            if (mode == "mismatch") { Check(Json(n.State).GetProperty("quarantined").GetBoolean() && Office.NativeQuarantined, "unproven identity quarantines all native work"); using (var refused = JsonDocument.Parse(await Office.RunAsync("excel", "1", "", "", testWorker: true))) Check(refused.RootElement.GetProperty("code").GetString() == "cleanup_unknown", "unknown cache cleanup refuses legacy render lane"); Office.NativeQuarantined = false; /* reset only after synthetic no-Office fixture */ }
        }
        foreach (string mode in new[] { "ok", "linger" })
        {
            using var n = new NativeExcel(policy, fake: mode);
            await n.ReadAsync(source, "Data", "A1", false, null);
            string? cleanup = Json(await n.CloseAsync()).GetProperty("lastCleanup").GetString();
            Check(cleanup == (mode == "ok" ? "graceful" : "stopped_after_quit") && n.WorkerPid is null && !policy.InternalDirectories.ToArray().Any(), "close reports " + cleanup);
        }
        foreach (bool cancel in new[] { false, true })
        {
            using var n = new NativeExcel(policy, timeout: cancel ? TimeSpan.FromSeconds(30) : FaultTimeout, fake: "ok");
            using var cts = new CancellationTokenSource();
            var reached = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            n.BeforePublication = async token => { reached.SetResult(); await Task.Delay(20000, token); };
            string output = Path.Combine(root, cancel ? "cancelled-output.xlsx" : "timeout-output.xlsx");
            Task<object> pending = n.ReadAsync(source, "Data", "A1", false, null, cts.Token, output);
            await reached.Task.WaitAsync(TimeSpan.FromSeconds(20));
            if (cancel) cts.Cancel();
            await Failure(() => pending, cancel ? "native_cancelled" : "native_timeout", cancel ? "cancel after worker save boundary" : "timeout at prepublication boundary");
            Check(!File.Exists(output) && Hash(source) == original && n.WorkerPid is null, "no late publication after " + (cancel ? "cancellation" : "timeout"));
        }
        using (var n = new NativeExcel(policy, fake: "ok"))
        {
            string macro = Path.Combine(root, "xlm.xlsx"); File.Copy(source, macro);
            using (var z = ZipFile.Open(macro, ZipArchiveMode.Update)) Put(z, "xl/macrosheets/sheet1.xml", "<macrosheet/>");
            await Failure(() => n.ReadAsync(macro, "Data", "A1", false, null), "unsupported_native_content", "XLM macro sheet refused");
            Check(n.WorkerPid is null, "XLM refusal occurs before Office activation");
            string links = Path.Combine(root, "relative-links.xlsx"); File.Copy(source, links);
            using (var z = ZipFile.Open(links, ZipArchiveMode.Update)) Put(z, "xl/externalLinks/_rels/externalLink1.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"link\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" TargetMode=\"External\" Target=\"../other.xlsx\"/></Relationships>");
            await Failure(() => n.ReadAsync(links, "Data", "A1", false, null, outputPath: Path.Combine(root, "relative-output.xlsx")), "unsupported_relative_link", "relative workbook link recalc refused");
            Check(n.WorkerPid is null, "relative link refusal occurs before Office activation");
        }
        foreach (string formula in new[] { "CELL(A1)", "INFO(A1)", "_xlfn.CELL(\"filename\")" })
        {
            using var n = new NativeExcel(policy, fake: "ok");
            string sensitive = Path.Combine(root, "path-" + Guid.NewGuid().ToString("N") + ".xlsx"); File.Copy(source, sensitive);
            using (var z = ZipFile.Open(sensitive, ZipArchiveMode.Update))
            {
                string xml; using (var r = new StreamReader(z.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = r.ReadToEnd();
                Put(z, "xl/worksheets/sheet1.xml", xml.Replace("<f>B2*2</f>", "<f>" + System.Security.SecurityElement.Escape(formula) + "</f>"));
            }
            await Failure(() => n.ReadAsync(sensitive, "Data", "D2", false, null, outputPath: sensitive + ".xlsx"), "unsupported_path_formula", "path-sensitive call refused (including dynamic arguments)");
            Check(n.WorkerPid is null, "path-formula refusal precedes Office activation");
        }
        using (var n = new NativeExcel(policy, fake: "ok"))
        {
            string literal = Path.Combine(root, "quoted-call.xlsx"); File.Copy(source, literal);
            using (var z = ZipFile.Open(literal, ZipArchiveMode.Update))
            {
                string xml; using (var r = new StreamReader(z.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = r.ReadToEnd();
                Put(z, "xl/worksheets/sheet1.xml", xml.Replace("<f>B2*2</f>", "<f>&quot;CELL(&quot;&quot;filename&quot;&quot;)&quot;</f>"));
            }
            await n.ReadAsync(literal, "Data", "D2", false, null, outputPath: Path.Combine(root, "quoted-output.xlsx"));
            Check(File.Exists(Path.Combine(root, "quoted-output.xlsx")), "quoted CELL token is not a function-call refusal");
        }
        string? previousDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            using var n = new NativeExcel(policy);
            await Failure(() => n.ReadAsync(source, "Data", "A1", false, null), "backend_unavailable", "disabled Office native request");
            Check(!Office.NativeQuarantined && n.WorkerPid is null, "disabled backend does not poison native cleanup state");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        using (var self = Process.GetCurrentProcess())
        {
            var identity = OwnedIdentity.From(self) with { StartedUtcTicks = self.StartTime.ToUniversalTime().Ticks + 1 };
            Check(!identity.Stop() && !self.HasExited, "ownership mismatch cannot terminate existing process");
            var running = OwnedIdentity.Running(self.ProcessName);
            Check(running(OwnedIdentity.From(self)) && !running(identity), "processes running before a start are recognised by PID and creation time");
        }
        string marker = Path.Combine(root, "parent-exit.txt");
        using (var harness = Process.Start(VerificationHost.StartInfo("native-parent-harness", marker))!)
        {
            var until = Stopwatch.StartNew();
            while (!File.Exists(marker) && until.Elapsed < TimeSpan.FromSeconds(15)) await Task.Delay(100);
            Check(File.Exists(marker), "parent-exit fixture worker started");
            // The harness renames the marker into place, and a rename holds the file open with delete
            // access until just after the new name is visible; File.ReadAllLines refuses that.
            string[] reported;
            using (var text = new StreamReader(new FileStream(marker, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)))
                reported = (await text.ReadToEndAsync()).Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
            int pid = int.Parse(reported[0]);
            using var child = Process.GetProcessById(pid);
            harness.Kill(false); await harness.WaitForExitAsync();
            await child.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            Check(child.HasExited, "fake owned worker exits after parent termination");
            // Parent death leaves the harness snapshot behind: the killed process cannot run
            // its cleanup and no other process may enumerate or delete unknown directories.
            // The test removes only the directory the harness reported, by its known file name,
            // after confirmed worker exit.
            string[] orphaned = reported[1..];
            bool Owned(string dir) => Path.GetDirectoryName(dir) == policy.InternalParent
                && System.Text.RegularExpressions.Regex.IsMatch(Path.GetFileName(dir), "^\\.folira-[0-9a-f]{32}$");
            Check(orphaned.Length == 1 && orphaned.All(Owned), "parent-exit harness reports its one internal snapshot directory");
            foreach (string dir in orphaned) { File.Delete(Path.Combine(dir, "working-" + Path.GetFileName(dir)[8..] + ".xlsx")); Directory.Delete(dir); }
            Check(!orphaned.Any(Directory.Exists), "orphaned harness snapshot removed by its known name");
        }
        using (var n = new NativeExcel(policy, idle: TimeSpan.FromMilliseconds(750), fake: "ok"))
        {
            await n.ReadAsync(source, "Data", "A1", false, null);
            int pid = n.WorkerPid!.Value; using var p = Process.GetProcessById(pid);
            await p.WaitForExitAsync().WaitAsync(TimeSpan.FromSeconds(10));
            for (int i = 0; i < 20 && n.WorkerPid is not null; i++) await Task.Delay(100);
            Check(n.WorkerPid is null, "idle shutdown clears worker/cache");
        }
        Check(Hash(source) == original, "fault tests preserve source hash");
        if (!real) { Console.WriteLine("SKIP real Office native tests (use --office)"); return; }
        var evidence = new List<object>();
        using (var n = new NativeExcel(policy))
        {
            var first = Json(await n.ReadAsync(source, "Data", "A1:G4", true, null)); evidence.Add(first);
            await File.WriteAllTextAsync(Path.Combine(directory, "first-native.json"), first.ToString());
            var native = first.GetProperty("native");
            using (var w = new WorkbookReader(source)) Check(w.Rows("Data", minRow: 2, maxRow: 2).Single().Cells.First(c => c.Address == "D2").RawValue == "999", "direct stored stale formula cache remains explicit");
            Check(native.GetProperty("macrosDisabled").GetBoolean() && native.GetProperty("externalLinkUpdatesDisabled").GetBoolean() && native.GetProperty("manualCalculation").GetBoolean(), "real macro/link/manual defaults observed");
            var items = native.GetProperty("items").EnumerateArray().ToArray();
            Check(items.First(x => x.GetProperty("address").GetString() == "A2").GetProperty("display").GetProperty("text").GetString() != "1234.5", "native displayed number differs from raw numeric value");
            Check(items.First(x => x.GetProperty("address").GetString() == "E1").GetProperty("display").GetProperty("mergeArea").GetString() == "E1:F1", "native merged area location");
            Check(items.First(x => x.GetProperty("address").GetString() == "E3").GetProperty("nativeValueType").GetString() == "number", "numeric HRESULT-shaped value remains numeric");
            Check(native.GetProperty("view").GetProperty("freezePanes").GetBoolean() && native.GetProperty("view").GetProperty("zoom").GetInt32() == 85, "native view properties");
            Check(items.First(x => x.GetProperty("address").GetString() == "D2").GetProperty("display").GetProperty("fillColor").GetString() == "FF0000", "effective conditional red fill observed");
            for (int i = 0; i < 5; i++)
            {
                var clock = Stopwatch.StartNew(); var read = Json(await n.ReadAsync(source, "Data", "A2:E2", false, null));
                evidence.Add(new { repeatedMs = clock.Elapsed.TotalMilliseconds, result = read });
                Check(read.GetProperty("cache").GetProperty("reused").GetBoolean(), "real repeated workbook reuse " + i);
            }
            var mixed = Json(await n.ReadAsync(source, "Data", "A2:G4", false, null));
            var cells = mixed.GetProperty("native").GetProperty("items").EnumerateArray().ToDictionary(x => x.GetProperty("address").GetString()!);
            Check(cells["A3"].GetProperty("nativeValue").GetString() == "=literal" && cells["A3"].GetProperty("formula").ValueKind == JsonValueKind.Null, "bulk mixed read keeps literal equals text distinct from formulas");
            Check(!cells["B3"].GetProperty("nativeValue").GetBoolean() && cells["D3"].GetProperty("nativeValueType").GetString() == "blank", "bulk mixed read preserves false and blanks");
            Check(cells["C3"].GetProperty("nativeValueType").GetString() == "error" &&
                cells["C3"].GetProperty("nativeValue").GetProperty("error").GetString() == "#N/A" &&
                cells["E3"].GetProperty("nativeValue").GetDouble() == -2146826281, "bulk mixed read distinguishes error values from HRESULT-shaped numbers");
            Check(cells["D2"].GetProperty("formula").GetString() == "=B2*2", "bulk mixed read preserves the native formula expression");
            var hinted = Json(await n.ReadAsync(source, "Data", "A2:E2", false, null, numberFormatHints: true));
            var hintedCells = hinted.GetProperty("native").GetProperty("items").EnumerateArray().ToDictionary(x => x.GetProperty("address").GetString()!);
            var dateHint = hintedCells["E2"].GetProperty("numberFormatHint");
            Check(hintedCells["E2"].GetProperty("nativeValue").GetDouble() == 1462 &&
                hintedCells["E2"].GetProperty("display").ValueKind == JsonValueKind.Null &&
                dateHint.GetProperty("dateSystem").GetString() == "1900" &&
                dateHint.GetProperty("interpretation").GetString()!.StartsWith("1904-01-01", StringComparison.Ordinal), "native mixed-range format hints identify dates without appearance or changing raw values");
            Check(hintedCells["B2"].GetProperty("numberFormatHint").GetProperty("interpretation").ValueKind == JsonValueKind.Null, "unformatted number remains uninterpreted");
            var uniform = Json(await n.ReadAsync(source, "Data", "E2", false, null, numberFormatHints: true));
            Check(uniform.GetProperty("native").GetProperty("items")[0].GetProperty("numberFormatHint").GetRawText() == dateHint.GetRawText(), "single-cell format hint agrees with mixed selection");
            // Copy/replacement is allowed between calls; fresh hash invalidates cache.
            string previous = first.GetProperty("source").GetProperty("revision").GetString()!;
            using (var z = ZipFile.Open(source, ZipArchiveMode.Update))
            {
                string xml; using (var r = new StreamReader(z.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = r.ReadToEnd();
                Put(z, "xl/worksheets/sheet1.xml", xml.Replace("<v>3</v>", "<v>4</v>"));
            }
            await Failure(() => n.ReadAsync(source, "Data", "A1", false, previous), "stale_revision", "changed source expected revision refused");
            var changed = Json(await n.ReadAsync(source, "Data", "B2", false, null));
            Check(!changed.GetProperty("cache").GetProperty("reused").GetBoolean() && changed.GetProperty("native").GetProperty("items")[0].GetProperty("nativeValue").GetInt32() == 4, "changed source invalidates native snapshot");
            string modified = Hash(source), output = Path.Combine(root, "recalculated.xlsx");
            var fresh = Json(await n.ReadAsync(source, "Data", "C2:D2", false, null, outputPath: output)); evidence.Add(fresh);
            using (var z = ReadingPackage.Open(output)) Check((string?)ReadingPackage.Load(z, "xl/workbook.xml").Root?.Element(ReadingPackage.S + "calcPr")?.Attribute("calcMode") == "manual", "manual calculation mode preserved in output");
            Check(File.Exists(output) && Hash(source) == modified, "working-copy publication leaves source unchanged");
            Check(fresh.GetProperty("native").GetProperty("items")[1].GetProperty("nativeValue").GetInt32() == 8, "fresh internal formula value after manual stale cache");
            Check(fresh.GetProperty("native").GetProperty("formulaErrorCount").GetInt32() == 3 && fresh.GetProperty("native").GetProperty("formulaErrors").EnumerateArray().Select(x => x.GetProperty("address").GetString()).Order().SequenceEqual(new[] { "C2", "F3", "G4" }), "formula error includes cell location");
            using (var w = new WorkbookReader(output)) Check(w.Ranges([new("Data", "C2:D2")], default).Any(), "saved recalculated package readable directly");
            await Failure(() => n.ReadAsync(source, "Data", "A1", false, null, outputPath: output), "output_exists", "existing output refused");
            try { await n.ReadAsync(source, "Data", "A1", false, null, outputPath: source); throw new InvalidOperationException(); } catch (ArgumentException) { Check(true, "source equals output refused"); }
            for (int i = 0; i < 4; i++)
            {
                string other = Path.Combine(root, "cache-" + i + ".xlsx"); File.Copy(source, other);
                var read = Json(await n.ReadAsync(other, "Data", "A1", false, null));
                Check(read.GetProperty("cache").GetProperty("cachedWorkbooks").GetInt32() <= 2, "real LRU bound " + i); evidence.Add(read);
            }
            var id = native.GetProperty("officeIdentity").Deserialize<OwnedIdentity>()!;
            var closed = Json(await n.CloseAsync()); Check(id.Exited() && CleanClose(closed), "real graceful settings restore and owned Excel exit");
        }
        await ExtraRealTests(policy, root, source, evidence, skipLongIdle);
        if (!skipBenchmark) await BenchmarkAsync(Path.Combine(directory, "benchmark"));
        else Console.WriteLine("SKIP repeated benchmark (--skip-benchmark)");
        await File.WriteAllTextAsync(Path.Combine(directory, "m3-native-measurements.json"), JsonSerializer.Serialize(evidence, Program.Json));
        // Official SDK protocol coverage, native tools and shutdown, without client config.
        var pi = Office.StartInfo("serve", "--root", root);
        await using (var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M3 test", Command = pi.FileName, Arguments = pi.ArgumentList.ToArray(), ShutdownTimeout = TimeSpan.FromSeconds(20) })))
        {
            var tools = await client.ListToolsAsync();
            Check(tools.Any(t => t.Name == "read_native_range") && tools.Any(t => t.Name == "recalculate_workbook"), "official SDK discovers native tool schemas");
            var response = await client.CallToolAsync("read_native_range", new Dictionary<string, object?> { ["path"] = source, ["sheet"] = "Data", ["range"] = "B2" });
            Check(response.IsError != true, "official SDK real native read");
            var hintArgs = new Dictionary<string, object?> { ["path"] = source, ["sheet"] = "Data", ["range"] = "D2:E2", ["pageSize"] = 1, ["numberFormatHints"] = true };
            var hintFirst = await client.CallToolAsync("read_native_range", hintArgs);
            using var hintJson = JsonDocument.Parse(hintFirst.Content.OfType<TextContentBlock>().Single().Text);
            hintArgs["continuation"] = hintJson.RootElement.GetProperty("data").GetProperty("native").GetProperty("pagination").Next();
            var hintSecond = await client.CallToolAsync("read_native_range", hintArgs);
            using var secondJson = JsonDocument.Parse(hintSecond.Content.OfType<TextContentBlock>().Single().Text);
            Check(hintSecond.IsError != true && secondJson.RootElement.GetProperty("data").GetProperty("native").GetProperty("items")[0].GetProperty("numberFormatHint").GetProperty("interpretation").GetString()!.StartsWith("1904-01-01", StringComparison.Ordinal), "official SDK continuation retains native date hints");
            hintArgs["numberFormatHints"] = false;
            var wrongHints = await client.CallToolAsync("read_native_range", hintArgs);
            using var wrongJson = JsonDocument.Parse(wrongHints.Content.OfType<TextContentBlock>().Single().Text);
            Check(wrongHints.IsError == true && wrongJson.RootElement.GetProperty("error").GetProperty("code").GetString() == "invalid_cursor", "native continuation binds the hint option");
            string source1904 = Path.Combine(root, "date1904.xlsx");
            File.Copy(source, source1904);
            using (var zip = ZipFile.Open(source1904, ZipArchiveMode.Update))
            {
                const string part = "xl/workbook.xml";
                string xml;
                using (var reader = new StreamReader(zip.GetEntry(part)!.Open())) xml = reader.ReadToEnd();
                Put(zip, part, xml.Replace("<bookViews>", "<workbookPr date1904='1'/><bookViews>"));
            }
            var hint1904 = await client.CallToolAsync("read_native_range", new Dictionary<string, object?> { ["path"] = source1904, ["sheet"] = "Data", ["range"] = "E2", ["numberFormatHints"] = true });
            using var json1904 = JsonDocument.Parse(hint1904.Content.OfType<TextContentBlock>().Single().Text);
            var cell1904 = json1904.RootElement.GetProperty("data").GetProperty("native").GetProperty("items")[0];
            var format1904 = cell1904.GetProperty("numberFormatHint");
            Check(hint1904.IsError != true && cell1904.GetProperty("nativeValue").GetDouble() == 1462 &&
                format1904.GetProperty("dateSystem").GetString() == "1904" &&
                format1904.GetProperty("interpretation").GetString()!.StartsWith("1908-01-02", StringComparison.Ordinal), "official SDK hint honors the workbook 1904 date system");
            var caps = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
            var cap = JsonDocument.Parse(caps.Content.OfType<TextContentBlock>().Single().Text).RootElement;
            Check(cap.GetProperty("data").GetProperty("nativeExcel").GetProperty("running").GetBoolean() && cap.GetProperty("data").GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() == 2, "capabilities expose running native cache without activation");
            // close_native_session was removed: the default idle cleanup closes the owned Excel.
            var idle = Stopwatch.StartNew();
            do
            {
                await Task.Delay(500);
                caps = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
                cap = JsonDocument.Parse(caps.Content.OfType<TextContentBlock>().Single().Text).RootElement;
            }
            while (idle.Elapsed < TimeSpan.FromSeconds(60) && cap.GetProperty("data").GetProperty("nativeExcel").GetProperty("running").GetBoolean());
            Check(!cap.GetProperty("data").GetProperty("nativeExcel").GetProperty("running").GetBoolean() && cap.GetProperty("data").GetProperty("nativeExcel").GetProperty("cachedWorkbooks").GetInt32() == 0, "capabilities observe the native cache closed by idle cleanup");
        }
        Check(!policy.InternalDirectories.ToArray().Any(), "normal shutdown removes all native snapshots");
    }
}
