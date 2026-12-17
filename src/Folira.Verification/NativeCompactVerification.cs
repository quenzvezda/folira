using System.Text;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class NativeCompactVerification
{
    static void Check(bool ok, string label) { if (!ok) throw new InvalidOperationException("FAIL: " + label); Console.WriteLine("PASS: " + label); }
    static JsonElement Data(CallToolResult result) { using var d = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text); if (result.IsError == true) throw new InvalidOperationException(d.RootElement.ToString()); return d.RootElement.GetProperty("data").Clone(); }
    static void Refusal(Action action, string code) { try { action(); } catch (FoliraException e) when (e.Code == code) { Check(true, "native output refusal " + code); return; } throw new InvalidOperationException("Expected " + code); }
    sealed class TestClock : TimeProvider
    {
        public long Seconds { get; set; }
        public override long TimestampFrequency => 1;
        public override long GetTimestamp() => Seconds;
    }

    public static async Task RunAsync(string directory, bool office = false)
    {
        if (Directory.Exists(directory)) throw new ArgumentException("Use fresh native output directory");
        Directory.CreateDirectory(directory); string path = Path.Combine(directory, "synthetic.xlsx");
        var items = new List<object>();
        for (int i = 0; i < 192; i++)
        {
            string address = ReadingPackage.Column(i % 16 + 1) + (i / 16 + 1);
            object? value = i switch { 0 => 0d, 1 => false, 2 => "", 3 => new { error = "#DIV/0!" }, 4 => null, < 37 => (double)i, _ => null };
            string type = i switch { 1 => "boolean", 2 => "text", 3 => "error", 4 => "blank", < 37 => "number", _ => "blank" };
            items.Add(new { sheet = "Data", address, nativeValue = value, nativeValueType = type, formula = i == 4 ? "=1+1" : null, semantics = "native in-memory value; manual calculation, not guaranteed stored cache", display = new { text = i == 0 ? "#######" : value?.ToString() ?? "", numberFormat = "General", fillColor = 16777215, fontColor = 0, bold = false, wrapText = false, merged = false, mergeArea = address, columnWidth = 9.14, rowHeight = 15, colorEncoding = "raw Office OLE_COLOR; low byte red (BGR integer layout)" } });
        }
        var response = new { source = new { path, revision = "sha256:synthetic" }, native = new { items, officeIdentity = new { pid = 123, synthetic = true } }, cache = new { reused = true } };
        var pages = new ReadPagination();
        JsonObject Project(string format = "compact", bool skip = false, int count = 200, int bytes = 220000, string? next = null, bool appearance = true, ReadPagination? pager = null, object? data = null)
            => NativeReadOutput.Project(data ?? response, pager ?? pages, path, "Data", "A1:P12", appearance, format, skip, count, bytes, next, default);
        var detailed = Project("detailed"); var compact = Project(); var filtered = Project(skip: true);
        Check(compact["native"]!["items"]!.AsArray().Count == 192 && filtered["native"]!["items"]!.AsArray().Count == 37, "native compact preserves coordinates and skip retains zero false empty error uncached formula");
        var ci = compact["native"]!["items"]!.AsArray();
        Check(ci[0]!["nativeValue"]!.GetValue<double>() == 0 && !ci[1]!["nativeValue"]!.GetValue<bool>() && ci[2]!["nativeValue"]!.GetValue<string>() == "" && ci[3]!["nativeValue"]!["error"]!.GetValue<string>() == "#DIV/0!" && ci[4]!["formula"]!.GetValue<string>() == "=1+1", "native value types/formula remain exact");
        Check(ci[0]!["display"]!["text"]!.GetValue<string>() == "#######" && compact["native"]!["columnWidths"]!["A"]!.GetValue<double>() == 9.14 && compact["native"]!["rowHeights"]!["1"]!.GetValue<int>() == 15, "native literal display and shared dimensions preserved");
        Check(compact["native"]!["schema"] is null && compact["native"]!["limitations"] is null && compact["target"] is null && detailed["native"]!["items"]!.AsArray().All(i => i!["semantics"] is null && i["display"]!["colorEncoding"] is null),
            "native output carries no static schema legend, limitations, request echo or per-cell semantics text");
        foreach (var item in ci)
        {
            var address = item!["address"]!.GetValue<string>(); var original = detailed["native"]!["items"]!.AsArray().Single(x => x!["address"]!.GetValue<string>() == address)!;
            Check(item["nativeValue"]?.ToJsonString() == original["nativeValue"]?.ToJsonString() && item["nativeValueType"]!.ToJsonString() == original["nativeValueType"]!.ToJsonString(), "native compact parity " + address);
        }
        var unavailable = JsonSerializer.SerializeToNode(response)!.AsObject();
        var missing = unavailable["native"]!["items"]!.AsArray()[0]!["display"]!;
        missing["rowHeight"] = null; missing["columnWidth"] = null; missing["numberFormat"] = null;
        var unavailableItem = Project(data: unavailable)["native"]!["items"]!.AsArray()[0]!["display"]!;
        Check(unavailableItem["rowHeightUnavailable"]!.GetValue<bool>() && unavailableItem["columnWidthUnavailable"]!.GetValue<bool>() && unavailableItem["numberFormatUnavailable"]!.GetValue<bool>(), "native unavailable dimensions/formats do not invent shared/default values");
        int Bytes(JsonObject data) => Encoding.UTF8.GetByteCount(Contract.Result("synthetic", data).Content.OfType<TextContentBlock>().First().Text);
        int detailedBytes = Bytes(detailed), compactBytes = Bytes(compact), sparseBytes = Bytes(filtered);
        Check(compactBytes < detailedBytes * .75 && sparseBytes < detailedBytes / 4, "native whole-envelope output reduction");
        string? cursor = null; var addresses = new List<string>(); int pageCount = 0;
        do
        {
            var p = Project(bytes: 4096, next: cursor); var ni = p["native"]!["items"]!.AsArray(); var pagination = p["native"]!["pagination"]!;
            Check(Encoding.UTF8.GetByteCount(ni.ToJsonString(Contract.OutputJson)) <= 4096 && pagination["itemJsonBytes"] is null, "native actual array byte bounds");
            addresses.AddRange(ni.Select(x => x!["address"]!.GetValue<string>())); cursor = pagination["next"]?.GetValue<string>(); pageCount++;
        } while (cursor is not null);
        Check(addresses.Count == 192 && addresses.Distinct().Count() == 192 && pageCount > 1, "native byte pages recover each address once");
        cursor = Project(count: 1)["native"]!["pagination"]!["next"]!.GetValue<string>();
        Refusal(() => Project(count: 2, next: cursor), "invalid_cursor");
        Refusal(() => Project(count: 1, next: cursor, skip: true), "invalid_cursor");
        Refusal(() => Project(count: 1, next: cursor, format: "detailed"), "invalid_cursor");
        Refusal(() => Project(count: 1, next: cursor, appearance: false), "invalid_cursor");
        Refusal(() => Project(count: 1, next: cursor, bytes: 20000), "invalid_cursor");
        Refusal(() => Project(count: 1, next: cursor, pager: new ReadPagination()), "invalid_cursor");
        var changed = JsonSerializer.SerializeToNode(response)!.AsObject(); changed["source"]!["revision"] = "sha256:changed";
        Refusal(() => Project(count: 1, next: cursor, data: changed), "stale_revision");
        var large = JsonSerializer.SerializeToNode(response)!.AsObject(); large["native"]!["items"]!.AsArray()[0]!["nativeValue"] = new string('x', 3000);
        Refusal(() => Project(bytes: 1024, data: large), "item_limit");
        // Root/revision validation occurs before cursor validation, and cursor refusal before COM.
        Fixture.Create(Path.Combine(directory, "source"), 10); string source = Path.Combine(directory, "source", "synthetic.xlsx");
        using (var tools = new Tools(new FilePolicy([directory])))
        {
            var bad = await tools.ReadNativeRange(source, "Data", "A1:B2", continuation: "not-a-cursor");
            using var d = JsonDocument.Parse(bad.Content.OfType<TextContentBlock>().First().Text);
            Check(bad.IsError == true && d.RootElement.GetProperty("error").GetProperty("code").GetString() == "invalid_cursor", "invalid native cursor refused before Office startup");
            Check(!JsonSerializer.SerializeToElement(tools.GetCapabilities()).GetProperty("data").GetProperty("nativeExcel").GetProperty("running").GetBoolean(), "invalid native cursor leaves worker unstarted");
        }
        var clock = new TestClock();
        var cache = new NativeReadCache(clock);
        for (int i = 0; i <= NativeReadCache.Capacity; i++)
        {
            cache.Store(i.ToString(), [(byte)i]);
            clock.Seconds++;
        }
        Refusal(() => cache.Get("0"), "continuation_expired");
        Check(cache.Get("1").SequenceEqual(new byte[] { 1 }), "cache retains the next oldest observation after capacity eviction");
        clock.Seconds = NativeReadCache.LifetimeSeconds + 1;
        Refusal(() => cache.Get("1"), "continuation_expired");
        Check(cache.Get("2").SequenceEqual(new byte[] { 2 }), "continuation cache lifetime is absolute and independent per observation");
        if (office) await Live(directory, source);
        await File.WriteAllTextAsync(Path.Combine(directory, "native-output.json"), JsonSerializer.Serialize(new { scope = "synthetic native projection plus optional live SDK", officeRequested = office, detailedContractTextBytes = detailedBytes, compactContractTextBytes = compactBytes, sparseContractTextBytes = sparseBytes, selectedCells = 192, populatedOrFormulaCells = 37, bytePages = pageCount }, Program.Json));
        Console.WriteLine($"Native output bytes detailed={detailedBytes}, compact={compactBytes}, sparse={sparseBytes}.");
    }
    static async Task Live(string directory, string source)
    {
        byte[] originalHash = SHA256.HashData(File.ReadAllBytes(source));
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira native compact", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "0" }, ShutdownTimeout = TimeSpan.FromSeconds(20) }));
        var args = new Dictionary<string, object?> { ["path"] = source, ["sheet"] = "Data", ["range"] = "A1:D5", ["appearance"] = true, ["pageSize"] = 5 };
        var first = Data(await client.CallToolAsync("read_native_range", args));
        Check(!first.GetProperty("native").GetProperty("items")[0].TryGetProperty("sheet", out _) && first.GetProperty("calculation").GetString() == "stored", "live SDK native default compact, marked as not recalculated");
        var owner = JsonSerializer.Deserialize<OwnedIdentity>(first.GetProperty("native").GetProperty("officeIdentity").GetRawText())!;
        string firstCursor = first.GetProperty("native").GetProperty("pagination").Next()!;
        string observationId = first.GetProperty("native").GetProperty("observation").GetProperty("id").GetString()!;
        // close_native_session was removed: wait for the server's own idle cleanup instead.
        var idle = System.Diagnostics.Stopwatch.StartNew();
        while (idle.Elapsed < TimeSpan.FromSeconds(60) && (!owner.Exited() || Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>())).GetProperty("nativeExcel").GetProperty("running").GetBoolean()))
            await Task.Delay(500);
        Check(owner.Exited(), "original Excel owner exited by idle cleanup before requesting any continuation");
        var addresses = new List<string>(); JsonElement data = first;
        while (true)
        {
            addresses.AddRange(data.GetProperty("native").GetProperty("items").EnumerateArray().Select(i => i.GetProperty("address").GetString()!));
            string? next = data.GetProperty("native").GetProperty("pagination").Next(); if (next is null) break;
            args["continuation"] = next; data = Data(await client.CallToolAsync("read_native_range", args));
            var observation = data.GetProperty("native").GetProperty("observation");
            Check(observation.GetProperty("reused").GetBoolean() && observation.GetProperty("id").GetString() == observationId, "live page reuses the exact original observation");
        }
        Check(addresses.Count == 20 && addresses.Distinct().Count() == 20, "live SDK native continuation covers requested rectangle");
        var caps = Data(await client.CallToolAsync("capabilities", new Dictionary<string, object?>()));
        Check(!caps.GetProperty("nativeExcel").GetProperty("running").GetBoolean(), "continuations did not restart Excel after idle cleanup");
        args["continuation"] = Guid.NewGuid().ToString("N") + firstCursor[32..];
        var tampered = await client.CallToolAsync("read_native_range", args);
        using (var envelope = JsonDocument.Parse(tampered.Content.OfType<TextContentBlock>().First().Text))
            Check(tampered.IsError == true && envelope.RootElement.GetProperty("error").GetProperty("code").GetString() == "invalid_cursor", "live cursor signature binds the observation identifier");
        string changedSource = Path.Combine(directory, "changed.xlsx");
        File.Copy(source, changedSource);
        args["path"] = changedSource;
        args.Remove("continuation");
        var changing = Data(await client.CallToolAsync("read_native_range", args));
        args["continuation"] = changing.GetProperty("native").GetProperty("pagination").Next();
        await File.AppendAllTextAsync(changedSource, "changed");
        var stale = await client.CallToolAsync("read_native_range", args);
        using (var envelope = JsonDocument.Parse(stale.Content.OfType<TextContentBlock>().First().Text))
            Check(stale.IsError == true && envelope.RootElement.GetProperty("error").GetProperty("code").GetString() == "stale_revision", "live native continuation refuses changed saved revision");
        args["path"] = source;
        args.Remove("continuation"); args["format"] = "detailed"; args["pageSize"] = 200; args["maxPageBytes"] = 220000;
        var detail = Data(await client.CallToolAsync("read_native_range", args));
        Check(detail.GetProperty("native").GetProperty("items")[0].GetProperty("display").TryGetProperty("columnWidth", out _), "live detailed mode preserves full appearance");
        var finalOwner = JsonSerializer.Deserialize<OwnedIdentity>(detail.GetProperty("native").GetProperty("officeIdentity").GetRawText())!;
        await client.DisposeAsync();
        var exit = System.Diagnostics.Stopwatch.StartNew();
        while (!finalOwner.Exited() && exit.Elapsed < TimeSpan.FromSeconds(30)) await Task.Delay(250);
        Check(finalOwner.Exited(), "live native output exact owner exited when the server shut down");
        Check(SHA256.HashData(File.ReadAllBytes(source)).SequenceEqual(originalHash), "live native compact reads preserve source bytes");
    }
}
