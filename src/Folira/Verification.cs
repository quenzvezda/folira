using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class Verification
{
    static void Check(bool condition, string label)
    {
        if (!condition)
            throw new InvalidOperationException("FAIL: " + label);
        Console.WriteLine("PASS: " + label);
    }

    static string AsJson(object value) => JsonSerializer.Serialize(value, Program.Json);
    public static async Task RunAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        string fixtures = Path.Combine(directory, "fixtures");
        Fixture.Create(fixtures, 100);
        string xlsx = Path.Combine(fixtures, "synthetic.xlsx"), docx = Path.Combine(fixtures, "synthetic.docx");
        var originalX = SHA256.HashData(await File.ReadAllBytesAsync(xlsx));
        var originalW = SHA256.HashData(await File.ReadAllBytesAsync(docx));
        string cells = AsJson(Direct.Read(xlsx, "Data", 99, 2));
        Check(cells.Contains("ITEM-000098") && cells.Contains("ITEM-000099"), "direct XLSX offset rows include both adjacent rows");
        Check(cells.Contains("not recalculated") && cells.Contains("B99*2"), "formula and cached-value semantics explicit");
        Check(AsJson(Direct.Read(docx)).Contains("ITEM-000001"), "DOCX table paragraphs extracted");
        bool bounded = false;
        try
        {
            Direct.Read(xlsx, "Data", 1, 101);
        }
        catch (ArgumentOutOfRangeException)
        {
            bounded = true;
        }

        Check(bounded, "oversized request rejected");
        var info = Office.StartInfo("serve", "--root", fixtures);
        var env = new Dictionary<string, string?>
        {
            ["FOLIRA_DISABLE_OFFICE"] = office ? "0" : "1"
        };
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira M0 test", Command = info.FileName, Arguments = info.ArgumentList.ToArray(), EnvironmentVariables = env, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var tools = await client.ListToolsAsync();
        Check(tools.Any(t => t.Name == "read_document") && tools.Any(t => t.Name == "render_document"), "actual MCP initialize/list-tools over stdio");
        var read = await client.CallToolAsync("read_document", new Dictionary<string, object?> { ["path"] = xlsx });
        Check(read.IsError != true && read.Content.OfType<TextContentBlock>().Any(t => t.Text.Contains("ITEM-000001")), "actual MCP document tool result");
        var capability = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        string caps = string.Join("", capability.Content.OfType<TextContentBlock>().Select(t => t.Text));
        Check(caps.Contains(office ? "detected" : "disabled"), office ? "Office registration distinct from activation" : "Office disabled simulation: server starts and direct read works");
        if (office)
        {
            foreach (var path in new[]
            {
                docx,
                xlsx
            }

            )
            {
                var render = await client.CallToolAsync("render_document", new Dictionary<string, object?> { ["path"] = path });
                Check(render.IsError != true, "MCP render " + Path.GetExtension(path) + " success: " + string.Join("", render.Content.OfType<TextContentBlock>().Select(t => t.Text)));
                if (Path.GetExtension(path) == ".docx")
                {
                    using var metadata = JsonDocument.Parse(render.Content.OfType<TextContentBlock>().First().Text);
                    Check(metadata.RootElement.GetProperty("data").GetProperty("native").GetProperty("sourcePageCount").GetInt32() >= 2 && metadata.RootElement.GetProperty("data").GetProperty("artifact").GetProperty("PageCount").GetInt32() == 1, "multipage Word source exported only requested first page");
                }

                var image = render.Content.OfType<ImageContentBlock>().Single();
                byte[] png = image.DecodedData.ToArray();
                Check(png.Length > 1000 && png.Take(8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }), "inline PNG artifact signature " + Path.GetExtension(path));
                await File.WriteAllBytesAsync(Path.Combine(directory, Path.GetExtension(path)[1..] + ".png"), png);
            }
        }

        var finalX = SHA256.HashData(await File.ReadAllBytesAsync(xlsx));
        var finalW = SHA256.HashData(await File.ReadAllBytesAsync(docx));
        Check(originalX.SequenceEqual(finalX) && originalW.SequenceEqual(finalW), "source hashes unchanged after direct/native reads");
        Console.WriteLine(office ? "Selftest complete; installed Office exercised with synthetic fixtures; no clean-host claim." : "Selftest complete; Office absence was simulated, not a separate Office-free machine.");
    }

    static long Uncompressed(string path)
    {
        using var zip = System.IO.Compression.ZipFile.OpenRead(path);
        return zip.Entries.Sum(e => e.Length);
    }

    public static async Task BenchmarkAsync(string directory, bool office)
    {
        Directory.CreateDirectory(directory);
        string fixtures = Path.Combine(directory, "fixtures");
        Fixture.Create(fixtures, 100000);
        string path = Path.Combine(fixtures, "synthetic.xlsx");
        using var samplerCancel = new CancellationTokenSource();
        long peakWorking = 0, peakPrivate = 0;
        var sampler = Task.Run(async () =>
        {
            while (!samplerCancel.IsCancellationRequested)
            {
                using var p = Process.GetCurrentProcess();
                peakWorking = Math.Max(peakWorking, p.WorkingSet64);
                peakPrivate = Math.Max(peakPrivate, p.PrivateMemorySize64);
                await Task.Delay(10);
            }
        });
        var watch = Stopwatch.StartNew();
        Direct.Read(path, "Data", 99990, 10);
        double cold = watch.Elapsed.TotalMilliseconds;
        var warm = new List<double>();
        for (int i = 0; i < 5; i++)
        {
            watch.Restart();
            Direct.Read(path, "Data", 99990, 10);
            warm.Add(watch.Elapsed.TotalMilliseconds);
        }

        long afterReads = Process.GetCurrentProcess().WorkingSet64;
        GC.Collect();
        GC.WaitForPendingFinalizers();
        await Task.Delay(1000);
        long idle = Process.GetCurrentProcess().WorkingSet64;
        var native = new List<JsonElement>();
        if (office)
            foreach (var kind in new[]
            {
                "excel",
                "excel",
                "word"
            }

            )
            {
                string input = Path.Combine(fixtures, kind == "excel" ? "synthetic.xlsx" : "synthetic.docx");
                string pdf = Path.Combine(directory, kind + "-" + native.Count + ".pdf");
                var result = await Office.RunAsync(kind, input, pdf, kind == "excel" ? "A99990:L99999" : "", benchmark: true);
                using (var nativeDoc = JsonDocument.Parse(result))
                {
                    var n = nativeDoc.RootElement;
                    if (!n.GetProperty("success").GetBoolean() || !n.GetProperty("ownedProcessExited").GetBoolean())
                        throw new InvalidOperationException("Native benchmark failure: " + result);
                    if (kind == "excel")
                    {
                        var values = n.GetProperty("observedValues");
                        if (values[0].GetDouble() != 3 || values[2].GetDouble() != 6)
                            throw new InvalidOperationException("Native known-answer B2=3, D2=6 failed");
                    }

                    native.Add(n.Clone());
                }

                if (File.Exists(pdf))
                {
                    watch.Restart();
                    await Pdf.RenderAsync(pdf, Path.ChangeExtension(pdf, "png"));
                    native.Add(JsonSerializer.SerializeToElement(new { pdfRenderMs = watch.Elapsed.TotalMilliseconds }));
                }
            }

        samplerCancel.Cancel();
        await sampler;
        var info = Office.StartInfo("serve", "--root", fixtures);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira benchmark", Command = info.FileName, Arguments = info.ArgumentList.ToArray() }));
        await Task.Delay(1000);
        var idleServer = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        await client.CallToolAsync("read_document", new Dictionary<string, object?> { ["path"] = path, ["startRow"] = 99990, ["rowCount"] = 10 });
        var activeServer = await client.CallToolAsync("capabilities", new Dictionary<string, object?>());
        var report = new
        {
            timestampUtc = DateTime.UtcNow,
            machine = new
            {
                os = System.Runtime.InteropServices.RuntimeInformation.OSDescription,
                architecture = System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture.ToString(),
                runtime = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
                cpuCount = Environment.ProcessorCount,
                totalMemoryBytes = GC.GetGCMemoryInfo().TotalAvailableMemoryBytes
            },
            fixture = new
            {
                rows = 100000,
                columns = 12,
                formulaCells = 99999,
                compressedBytes = new FileInfo(path).Length,
                uncompressedBytes = Uncompressed(path),
                sha256 = Convert.ToHexString(SHA256.HashData(await File.ReadAllBytesAsync(path))),
                lookup = "Data rows 99990..99999; streaming scan, no cached index"
            },
            mcp = new
            {
                idle = string.Join("", idleServer.Content.OfType<TextContentBlock>().Select(t => t.Text)),
                afterRead = string.Join("", activeServer.Content.OfType<TextContentBlock>().Select(t => t.Text))
            },
            direct = new
            {
                firstReadMs = cold,
                warmReadMs = warm,
                afterReadsWorkingSetBytes = afterReads,
                idleAfterGcAnd1SecondBytes = idle,
                peakWorkingSetBytes = peakWorking,
                peakPrivateBytes = peakPrivate
            },
            native,
            method = "Run in a fresh process; first read is process-cold only, OS file cache is NOT flushed. 10ms parent memory sampling starts after fixture generation; includes reads and later PDF work. Native peaks use OS process counters; idle holds workbook open for 1 second in benchmark only. No persistent workbook reuse; second Excel sample reopens. Idle is measured after direct reads only. Native worker output reports owned process exit."
        };
        string json = AsJson(report);
        await File.WriteAllTextAsync(Path.Combine(directory, "baseline.json"), json);
        Console.WriteLine(json);
    }
}
