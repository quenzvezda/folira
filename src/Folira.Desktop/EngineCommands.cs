using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Folira.Desktop;

internal sealed class EngineCommands
{
    public string Executable { get; } = FindEngine();

    static string FindEngine()
    {
        string alongside = Path.Combine(AppContext.BaseDirectory, "folira.exe");
        return File.Exists(alongside)
            ? alongside
            : Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "folira.exe"));
    }

    public async Task<CommandResult> RunAsync(IEnumerable<string> arguments)
    {
        if (!File.Exists(Executable))
            throw new InvalidOperationException("The Folira engine was not found. Open the companion from the installed Folira folder.");

        var start = new ProcessStartInfo(Executable)
        {
            WorkingDirectory = Path.GetDirectoryName(Executable)!,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };
        foreach (string argument in arguments)
            start.ArgumentList.Add(argument);

        using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start the Folira engine.");
        var output = process.StandardOutput.ReadToEndAsync();
        var error = process.StandardError.ReadToEndAsync();
        await process.WaitForExitAsync();
        return new CommandResult(process.ExitCode, await output, await error);
    }
}

internal sealed record CommandResult(int ExitCode, string Output, string Error)
{
    public JsonElement? FindReport(string expectedProperty)
        => FindReport(Output, expectedProperty) ?? FindReport(Error, expectedProperty);

    static JsonElement? FindReport(string text, string expectedProperty)
    {
        try
        {
            var reader = new Utf8JsonReader(Encoding.UTF8.GetBytes(text), new JsonReaderOptions { AllowMultipleValues = true });
            while (reader.Read())
            {
                using var document = JsonDocument.ParseValue(ref reader);
                if (document.RootElement.ValueKind == JsonValueKind.Object &&
                    document.RootElement.TryGetProperty(expectedProperty, out _))
                    return document.RootElement.Clone();
            }
        }
        catch (JsonException) { }
        return null;
    }
}

internal static class ReportFields
{
    public static JsonElement Property(this JsonElement value, string name)
        => value.ValueKind == JsonValueKind.Object && value.TryGetProperty(name, out var field) ? field : default;

    public static string? String(this JsonElement value, string name)
    {
        var field = value.Property(name);
        return field.ValueKind == JsonValueKind.String ? field.GetString() : null;
    }
}
