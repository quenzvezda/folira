using System.ComponentModel;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol.Server;
using ModelContextProtocol.Protocol;

namespace Folira;

public static class Program
{
    internal static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true
    };
    public static async Task<int> Main(string[] args)
    {
        try
        {
            string command = args.FirstOrDefault() ?? "help";
            switch (command)
            {
                case "serve":
                    var builder = Host.CreateApplicationBuilder();
                    builder.Logging.ClearProviders();
                    builder.Logging.AddConsole(o => o.LogToStandardErrorThreshold = LogLevel.Trace);
                    builder.Services.AddMcpServer().WithStdioServerTransport().WithTools<Tools>();
                    await builder.Build().RunAsync();
                    return 0;
                case "doctor":
                    Console.WriteLine(JsonSerializer.Serialize(Capabilities.Report(), Json));
                    if (args.Contains("--test-office"))
                    {
                        var root = Path.Combine(Path.GetTempPath(), "folira-doctor-" + Guid.NewGuid().ToString("N"));
                        Fixture.Create(root, 10);
                        string excel = await Office.RunAsync("excel", Path.Combine(root, "synthetic.xlsx"), Path.Combine(root, "excel.pdf"), "A1:D10");
                        Console.WriteLine(excel);
                        string word = await Office.RunAsync("word", Path.Combine(root, "synthetic.docx"), Path.Combine(root, "word.pdf"), "");
                        Console.WriteLine(word);
                        Console.WriteLine($"Disposable probe artifacts: {root}");
                        using var ex = JsonDocument.Parse(excel);
                        using var wo = JsonDocument.Parse(word);
                        if (!ex.RootElement.GetProperty("success").GetBoolean() || !wo.RootElement.GetProperty("success").GetBoolean())
                            return 1;
                    }

                    return 0;
                case "office-worker":
                    return Office.Worker(args.Skip(1).ToArray());
                case "fixtures":
                    Fixture.Create(Path.GetFullPath(args[1]), args.Length > 2 ? int.Parse(args[2]) : 100000);
                    return 0;
                case "selftest":
                    await Verification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"));
                    return 0;
                case "benchmark":
                    await Verification.BenchmarkAsync(Path.GetFullPath(args[1]), args.Contains("--office"));
                    return 0;
                default:
                    Console.WriteLine("Folira M0 experimental: serve | doctor [--test-office] | fixtures <directory> [rows] | selftest <directory> [--office] | benchmark <directory> [--office]");
                    return 0;
            }
        }
        catch (Exception e)
        {
            Console.Error.WriteLine($"{e.GetType().Name}: {e.Message}");
            return 1;
        }
    }
}

public static class Capabilities
{
    public static object Report() => new
    {
        prototype = "M0",
        runtime = System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription,
        runtimeDirectory = System.Runtime.InteropServices.RuntimeEnvironment.GetRuntimeDirectory(),
        processMemory = Memory(),
        directXlsx = "available: stored values/formulas; not recalculated",
        directDocx = "available: main-body paragraphs/tables only",
        excel = State("Excel.Application"),
        word = State("Word.Application"),
        pdfImage = "Windows.Data.Pdf; tested separately by selftest --office",
        officeDisabled = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1",
        limitations = new[]
        {
            "No file-root sandbox in M0: use trusted local files only",
            "No hard recovery of hung Office; timeout never claims cleanup",
            "No persistent Office cache",
            "Windows 10 build 19041+ x64 prototype only"
        }
    };
    static object Memory()
    {
        using var p = System.Diagnostics.Process.GetCurrentProcess();
        return new
        {
            workingSetBytes = p.WorkingSet64,
            privateBytes = p.PrivateMemorySize64,
            peakWorkingSetBytes = p.PeakWorkingSet64
        };
    }

    static object State(string progId) => new
    {
        registration = Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1" ? "disabled" : Type.GetTypeFromProgID(progId) is null ? "unavailable" : "detected",
        activation = "not-tested"
    };
}

[McpServerToolType]
public class Tools
{
    [McpServerTool(Name = "capabilities"), Description("Report direct/native availability. Registration does not activate Office. M0 trusted local files only.")]
    public static object GetCapabilities() => Capabilities.Report();
    [McpServerTool(Name = "read_document"), Description("Read bounded stored XLSX cells (formula caches are not recalculated) or DOCX main-body text. Local saved trusted files only; no writes.")]
    public static object ReadDocument(string path, string sheet = "Data", int startRow = 1, int rowCount = 20) => Direct.Read(path, sheet, startRow, rowCount);
    [McpServerTool(Name = "render_document"), Description("Render first Word page or bounded Excel print range as inline PNG using isolated native Office and Windows PDF. Clipboard is untouched. Requires Office. Source opened read-only; no save.")]
    public static async Task<CallToolResult> RenderDocument(string path, string range = "A1:D10")
    {
        string output = Path.Combine(Path.GetTempPath(), "folira-artifacts", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(output);
        string kind = Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".xlsx" => "excel",
            ".docx" => "word",
            _ => throw new ArgumentException("Only .xlsx/.docx accepted")
        };
        var result = await Office.RunAsync(kind, Path.GetFullPath(path), Path.Combine(output, "preview.pdf"), range);
        using var native = JsonDocument.Parse(result);
        if (!native.RootElement.GetProperty("success").GetBoolean())
            return new CallToolResult
            {
                IsError = true,
                Content = [new TextContentBlock
                {
                    Text = result
                }

                ]
            };
        var artifact = await Pdf.RenderAsync(Path.Combine(output, "preview.pdf"), Path.Combine(output, "preview.png"));
        return new CallToolResult
        {
            Content = [new TextContentBlock
            {
                Text = JsonSerializer.Serialize(new { artifact, native = native.RootElement.Clone(), method = "native print-layout page preview (includes margins/whitespace; not cropped screenshot) → PDF → Windows.Data.Pdf, first page only", cleanup = "temporary artifacts retained; delete output directory after review" })
            }, ImageContentBlock.FromBytes(await File.ReadAllBytesAsync(artifact.Path), "image/png")]
        };
    }
}
