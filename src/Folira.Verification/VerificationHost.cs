using System.Diagnostics;
using System.Text.Json;

namespace Folira;

// Entry point of folira-verify.exe, the build and test tool that hosts the verification
// commands. Checks that start a server, an Office worker or doctor launch the real product
// executable: folira.exe next to this tool, or the path given with --product.
public static class VerificationHost
{
    const string ProductOption = "--product";

    public static async Task<int> Main(string[] arguments)
    {
        string[] args = arguments;
        // client-registration-test starts this tool as a fake claude/codex CLI (--client-exe).
        if (Environment.GetEnvironmentVariable(ClientRegistrationVerification.FakeClientVariable) is "claude" or "codex" && arguments.FirstOrDefault() == "mcp")
            return ClientRegistrationVerification.FakeClient(Environment.GetEnvironmentVariable(ClientRegistrationVerification.FakeClientVariable)!, arguments);
        try
        {
            args = SelectProduct(arguments);
            DisableReportsForVerification(args.FirstOrDefault());
            // Servers and tools under test never see the user's workbook history: this directory does not exist.
            Environment.SetEnvironmentVariable(WorkbookHistory.DirectoryVariable, Path.Combine(Path.GetTempPath(), "folira-verify-history-" + Guid.NewGuid().ToString("N")));
            switch (args.FirstOrDefault() ?? "help")
            {
                case "reports-test": await IssueReportVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "access-test": await AccessVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "compact-reading-test": await CompactReadingVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "tabular-test": await TabularVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "legacy-test": await LegacyVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "html-test": await HtmlVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "client-registration-test": await ClientRegistrationVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "date-lookup-test": await DateLookupVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "excel-direct-test": await ExcelDirectVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "agent-eval-test": await AgentEvaluation.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "native-output-test": await NativeCompactVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "restructure-test": await RestructureVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "excel-edit-test": await ExcelEditingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "deep-render-test": await DeepRenderVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "native-read-limit-test": await NativeReadLimitVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "hardening-test": await HardeningVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--load")); return 0;
                case "readiness-test": await ReadinessVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "render-test": await RenderVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--clipping-only"), args.Contains("--lease-only")); return 0;
                case "writing-test": await WritingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "word-test": await WordVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "native-test": await NativeVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office"), args.Contains("--skip-benchmark"), args.Contains("--skip-long-idle")); return 0;
                case "native-parent-harness": await NativeVerification.Harness(Path.GetFullPath(args[1])); return 0;
                case "test-worker": if (args[1] == "malformed") { Console.WriteLine("invalid-worker-output"); return 1; } await Task.Delay(int.Parse(args[1])); Console.WriteLine("{\"success\":true}"); return 0;
                case "fixtures": Fixture.Create(Path.GetFullPath(args[1]), args.Length > 2 ? int.Parse(args[2]) : 100000); return 0;
                case "selftest": await Verification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "foundation-test": await FoundationVerification.RunAsync(Path.GetFullPath(args[1])); return 0;
                case "reading-test": await ReadingVerification.RunAsync(Path.GetFullPath(args[1]), args.Contains("--skip-benchmark")); return 0;
                case "benchmark": await Verification.BenchmarkAsync(Path.GetFullPath(args[1]), args.Contains("--office")); return 0;
                case "help":
                    Console.WriteLine(
                        "folira-verify [--product <path to folira.exe>] <command>. Without --product, folira.exe next to this tool is used.\n"
                        + "Commands: access-test | foundation-test | reading-test [--skip-benchmark] | native-test [--office] [--skip-benchmark] [--skip-long-idle]"
                        + " | writing-test [--office] | word-test [--office] | reports-test | render-test [--office] [--clipping-only] [--lease-only]"
                        + " | readiness-test [--office] | hardening-test [--office] [--load] | compact-reading-test | date-lookup-test | excel-direct-test | agent-eval-test | tabular-test | legacy-test [--office] | html-test | client-registration-test"
                        + " | native-output-test [--office] | restructure-test [--office] | excel-edit-test [--office] | deep-render-test [--office]"
                        + " | native-read-limit-test [--office] | selftest [--office] | benchmark [--office], each followed by a fresh directory;"
                        + " fixtures <directory> [rows].");
                    return 0;
                default: throw new ArgumentException("Unknown command");
            }
        }
        catch (Exception e)
        {
            if (!e.Message.StartsWith("FAIL:", StringComparison.Ordinal)) Console.Error.WriteLine(e.ToString());
            // A test tool, not the product: failed checks and unexpected exceptions are shown in
            // full, and a failed check keeps its greppable "FAIL: <label>" line.
            bool failedCheck = e.Message.StartsWith("FAIL:", StringComparison.Ordinal);
            if (failedCheck) Console.Error.WriteLine(e.Message);
            Console.Error.WriteLine(JsonSerializer.Serialize(new
            {
                success = false,
                code = e is FoliraException f ? f.Code : failedCheck ? "check_failed" : "command_failed",
                message = e is FoliraException || failedCheck ? e.Message : e.GetType().FullName + ": " + e.Message,
            }, Program.ErrorJson));
            return 1;
        }
    }

    // Removes the leading --product option and points the product launcher at that executable.
    static string[] SelectProduct(string[] arguments)
    {
        string product = Path.Combine(AppContext.BaseDirectory, "folira.exe");
        string[] rest = arguments;
        if (arguments.FirstOrDefault() == ProductOption)
        {
            if (arguments.Length < 2) throw new ArgumentException("--product requires the path of folira.exe");
            product = Path.GetFullPath(arguments[1]);
            rest = arguments[2..];
        }
        // The fake legacy worker and fixture generation never start the product.
        bool needsProduct = rest.FirstOrDefault() is not (null or "help" or "test-worker" or "fixtures");
        if (needsProduct && !File.Exists(product))
            throw new FoliraException("product_not_found", "folira.exe was not found next to folira-verify.exe.", "Pass --product <path to the published folira.exe>.");
        Office.ProductExecutable = product;
        // In-process lifecycle checks observe native_busy itself; servers they start keep
        // the product's own lane wait.
        Office.LaneWait = TimeSpan.Zero;
        return rest;
    }

    // Verification commands must not fill the maintainer's real reports directory. Child
    // servers inherit this process-level setting; the reports test opts its children back in.
    static void DisableReportsForVerification(string? command)
    {
        if (command is not null && (command.EndsWith("-test") || command is "selftest" or "benchmark" or "native-parent-harness"))
        {
            Environment.SetEnvironmentVariable(IssueReportOptions.DisableVariable, "off");
            // Servers started by checks add cache and memory diagnostics to capabilities.
            Environment.SetEnvironmentVariable(Capabilities.DiagnosticsVariable, "1");
        }
    }

    // Starts this verification tool again, for checks that need a separate parent process,
    // with the same product executable.
    internal static ProcessStartInfo StartInfo(params string[] args)
    {
        var start = new ProcessStartInfo(Environment.ProcessPath!)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        if (Path.GetFileNameWithoutExtension(start.FileName).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            start.ArgumentList.Add(typeof(VerificationHost).Assembly.Location);
        start.ArgumentList.Add(ProductOption);
        start.ArgumentList.Add(Office.ProductExecutable);
        foreach (string arg in args)
            start.ArgumentList.Add(arg);
        return start;
    }
}

internal static class PageJson
{
    // pagination.next is omitted on the last page.
    internal static string? Next(this JsonElement pagination) => pagination.TryGetProperty("next", out var next) ? next.GetString() : null;
}
