using System.Diagnostics;
using System.Text.Json;
using ModelContextProtocol.Protocol;

namespace Folira;

// native-read-limit-test <fresh-directory> [--office]. Synthetic fixtures only. The default
// run checks the selection bounds before activation; --office measures native read time,
// worker observation size and paged response size across selection sizes.
public static class NativeReadLimitVerification
{
    static void Check(bool value, string label)
    {
        if (!value) throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static (bool Error, JsonElement Root) Parse(CallToolResult result)
    {
        using var doc = JsonDocument.Parse(result.Content.OfType<TextContentBlock>().First().Text);
        return (result.IsError == true, doc.RootElement.Clone());
    }

    static void Error(CallToolResult result, string code, string label)
    {
        var (error, root) = Parse(result);
        string? actual = error ? root.GetProperty("error").GetProperty("code").GetString() : null;
        Check(error && actual == code, label + " (" + actual + ")");
    }

    static int Cells(string range)
    {
        var r = ReadingPackage.Rectangle(range);
        return (r.C2 - r.C1 + 1) * (r.R2 - r.R1 + 1);
    }

    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        Fixture.Create(directory, 2000);
        string source = Path.Combine(directory, "synthetic.xlsx");
        var policy = new FilePolicy([directory]);
        string? previousDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE");
        try
        {
            Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", "1");
            using var tools = new Tools(policy);
            string tooMany = "A1:J" + (NativeReadLimits.MaxCells / 10 + 1);
            Error(await tools.ReadNativeRange(source, "Data", tooMany), "selection_limit", "plain native read above " + NativeReadLimits.MaxCells + " cells refused");
            string tooManyAppearance = "A1:J" + (NativeReadLimits.MaxAppearanceCells / 10 + 1);
            Error(await tools.ReadNativeRange(source, "Data", tooManyAppearance, appearance: true), "selection_limit", "appearance read above " + NativeReadLimits.MaxAppearanceCells + " cells refused");
            Error(await tools.RecalculateWorkbook(source, Path.Combine(directory, "recalc.xlsx"), "Data", "A1:J21"), "selection_limit", "recalculation keeps its 200 selected-cell bound");
            Error(await tools.ReadNativeRange(source, "Data", "A1:J" + NativeReadLimits.MaxCells / 10), "backend_unavailable", "largest plain selection passes the bound and reaches the native stage");
            Check(!Office.Busy && !File.Exists(Path.Combine(directory, "recalc.xlsx")), "selection refusals precede Office activation");
        }
        finally { Environment.SetEnvironmentVariable("FOLIRA_DISABLE_OFFICE", previousDisabled); }
        if (!office)
        {
            Console.WriteLine("SKIP: native read measurements require --office; selection bounds completed.");
            return;
        }
        await Measure(policy, directory, source);
    }

    static async Task Measure(FilePolicy policy, string directory, string source)
    {
        var evidence = new List<object>();
        var cases = new List<(string Range, bool Appearance, bool Hints)>
        {
            ("A2:L17", false, false), ("A2:J101", false, false), ("A2:J251", false, false), ("A2:J501", false, false), ("A2:J1001", false, false),
            ("A2:L17", true, false), ("A2:J101", true, false), ("A2:J251", true, false), ("A2:J501", true, false),
            ("A2:J501", false, true)
        };
        using (var native = new NativeExcel(policy))
        {
            // Warm the owned application and the snapshot once, as repeated reads do.
            await native.ReadAsync(source, "Data", "A1", false, null);
            foreach (var (range, appearance, hints) in cases)
            {
                if (Cells(range) > (appearance ? NativeReadLimits.MaxAppearanceCells : NativeReadLimits.MaxCells)) continue;
                var clock = Stopwatch.StartNew();
                object response = await native.ReadAsync(source, "Data", range, appearance, null, numberFormatHints: hints);
                double ms = clock.Elapsed.TotalMilliseconds;
                int bytes = JsonSerializer.SerializeToUtf8Bytes(response).Length;
                evidence.Add(new { kind = "worker", range, cells = Cells(range), appearance, numberFormatHints = hints, readMs = ms, observationBytes = bytes });
                Console.WriteLine($"MEASURE: worker {range} ({Cells(range)} cells, appearance={appearance}, hints={hints}): {ms:F0} ms, observation {bytes} bytes");
            }
            // Before this change a 5000-cell area needed 25 separate 200-cell calls.
            var split = Stopwatch.StartNew();
            for (int row = 2; row < 502; row += 20)
                await native.ReadAsync(source, "Data", $"A{row}:J{row + 19}", false, null);
            evidence.Add(new { kind = "worker-split", range = "A2:J501", calls = 25, totalMs = split.Elapsed.TotalMilliseconds });
            Console.WriteLine($"MEASURE: worker A2:J501 as 25 x 200-cell calls: {split.Elapsed.TotalMilliseconds:F0} ms");
            await native.CloseAsync();
        }

        using (var tools = new Tools(policy))
        {
            foreach (var (range, appearance) in new[] { ("A2:L17", false), ("A2:J501", false), ("A2:J101", true) })
            {
                if (Cells(range) > (appearance ? NativeReadLimits.MaxAppearanceCells : NativeReadLimits.MaxCells)) continue;
                var clock = Stopwatch.StartNew();
                var result = await tools.ReadNativeRange(source, "Data", range, appearance);
                double firstMs = clock.Elapsed.TotalMilliseconds;
                int firstBytes = result.Content.OfType<TextContentBlock>().First().Text.Length;
                var addresses = new List<string>();
                int pages = 0;
                string? next = null;
                do
                {
                    if (pages > 0) result = await tools.ReadNativeRange(source, "Data", range, appearance, continuation: next);
                    var (error, root) = Parse(result);
                    if (error) throw new InvalidOperationException(root.ToString());
                    var nativeData = root.GetProperty("data").GetProperty("native");
                    addresses.AddRange(nativeData.GetProperty("items").EnumerateArray().Select(i => i.GetProperty("address").GetString()!));
                    var pagination = nativeData.GetProperty("pagination");
                    next = pagination.TryGetProperty("next", out var n) && n.ValueKind == JsonValueKind.String ? n.GetString() : null;
                    pages++;
                }
                while (next is not null);
                double totalMs = clock.Elapsed.TotalMilliseconds;
                Check(addresses.Count == Cells(range) && addresses.Distinct().Count() == Cells(range), $"paged native read {range} (appearance={appearance}) covers every cell once");
                evidence.Add(new { kind = "tool", range, cells = Cells(range), appearance, firstPageMs = firstMs, firstPageResponseChars = firstBytes, pages, allPagesMs = totalMs });
                Console.WriteLine($"MEASURE: tool {range} (appearance={appearance}): first page {firstMs:F0} ms / {firstBytes} chars, {pages} pages, all pages {totalMs:F0} ms");
            }
            var (closeError, closed) = Parse(await tools.CloseNativeSession());
            Check(!closeError && closed.GetProperty("data").GetProperty("lastCleanup").GetString() == "graceful", "native session closes gracefully after large reads");
        }
        Check(!policy.InternalDirectories.Any() && !Office.NativeQuarantined, "no retained snapshots or quarantine after large native reads");
        await File.WriteAllTextAsync(Path.Combine(directory, "native-read-measurements.json"), JsonSerializer.Serialize(evidence, Program.Json));
    }
}
