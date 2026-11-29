using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Folira;

public static class Diagnostics
{
    public static string Version => typeof(Program).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "unknown";
    public static int Config(string[] args)
    {
        if (args.Length != 2 || args[0] != "--root") throw new ArgumentException("Expected config --root <absolute-existing-directory>");
        _ = new FilePolicy([args[1]]);
        // A neutral launch descriptor; product-specific wrappers are documented separately.
        Console.WriteLine(JsonSerializer.Serialize(new { command = Path.Combine(AppContext.BaseDirectory, "folira.exe"), args = new[] { "serve", "--root", args[1] }, transport = "stdio", note = "Launch descriptor only; does not modify any client configuration." }, Program.Json));
        return 0;
    }
    public static void ValidateDoctor(string[] args)
    {
        bool live = false, report = false;
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] == "--test-office" && !live) live = true;
            else if (args[i] == "--report" && !report && ++i < args.Length)
            {
                report = true;
                if (!Path.IsPathFullyQualified(args[i]) || File.Exists(args[i]) || !Directory.Exists(Path.GetDirectoryName(args[i])))
                    throw new ArgumentException("Report needs a new absolute file path with an existing parent directory.");
            }
            else throw new ArgumentException("Expected doctor [--test-office] [--report <new-absolute-json-path>]");
        }
    }
    public static async Task DoctorReport(string[] args, bool ok)
    {
        JsonObject report = JsonSerializer.SerializeToNode(Capabilities.Report())!.AsObject();
        // Exportable diagnostics omit installation/user paths and document contents.
        report.Remove("runtimeDirectory");
        report["diagnostics"] = JsonSerializer.SerializeToNode(new { schemaVersion = 1, liveOfficeRequested = args.Contains("--test-office"), success = ok, operatingSystem = Environment.OSVersion.VersionString, architecture = RuntimeInformation.ProcessArchitecture.ToString(), signing = "unsigned local candidate; no publisher verification", cleanHostValidated = false, fullProductClientMatrixValidated = false });
        string json = report.ToJsonString(Program.Json);
        int index = Array.IndexOf(args, "--report");
        if (index >= 0)
        {
            await using var output = new FileStream(args[index + 1], FileMode.CreateNew, FileAccess.Write, FileShare.None);
            await using var writer = new StreamWriter(output);
            await writer.WriteAsync(json);
        }
        Console.WriteLine(json);
    }
}
