using ModelContextProtocol.Client;

namespace Folira;

// Official SDK discovery and JSON calls for the second Word wave.
public static partial class WordEditingVerification
{
    static async Task Protocol(string directory)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions { Name = "Folira Word wave 2 test", Command = start.FileName, Arguments = start.ArgumentList.ToArray(), EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" }, ShutdownTimeout = TimeSpan.FromSeconds(10) }));
        var list = await client.ListToolsAsync();
        string[] names = ["replace_word_text", "fill_word_template", "edit_word", "read"];
        Check(names.All(n => list.Any(t => t.Name == n)), "official SDK discovers replace_word_text and fill_word_template");
        // read now serves workbooks too; selftest bounds every description at 360 characters.
        var lengths = names.Where(n => n != "read").Select(n => list.Single(t => t.Name == n).Description!.Length).ToArray();
        Check(lengths.All(l => l <= 350), "Word tool descriptions stay short (" + string.Join(", ", lengths) + " characters)");
        Check(list.Single(t => t.Name == "read").JsonSchema.ToString().Contains("\"includeRevisions\"") && list.Single(t => t.Name == "fill_word_template").JsonSchema.ToString().Contains("\"values\""), "schemas expose includeRevisions and template values");

        string path = Path.Combine(directory, "sdk-wave2.docx");
        Data(await client.CallToolAsync("create_word", new Dictionary<string, object?>
        {
            ["outputPath"] = path,
            ["document"] = new { blocks = new object[] { new { type = "paragraph", text = "Dear {{name}}, see Alpha and Alpha." }, new { type = "table", rows = new[] { new[] { "Key", "Value" }, new[] { "A", "{{value}}" } } } } },
        }));
        string filled = Path.Combine(directory, "sdk-wave2-filled.docx");
        var fill = Data(await client.CallToolAsync("fill_word_template", new Dictionary<string, object?>
        {
            ["path"] = path,
            ["outputPath"] = filled,
            ["expectedRevision"] = Revision(path),
            ["values"] = new Dictionary<string, string> { ["name"] = "Ada", ["value"] = "42" },
        })).GetProperty("fill");
        Check(fill.GetProperty("replacedCount").GetInt32() == 2, "fill_word_template over JSON");
        string replaced = Path.Combine(directory, "sdk-wave2-replaced.docx");
        var replacement = Data(await client.CallToolAsync("replace_word_text", new Dictionary<string, object?>
        {
            ["path"] = filled,
            ["outputPath"] = replaced,
            ["expectedRevision"] = Revision(filled),
            ["find"] = "Alpha",
            ["replace"] = "Beta",
            ["expectedCount"] = 2,
        })).GetProperty("replacement");
        Check(replacement.GetProperty("replacedCount").GetInt32() == 2, "replace_word_text over JSON with expectedCount");
        string cell = Path.Combine(directory, "sdk-wave2-cell.docx");
        Data(await client.CallToolAsync("edit_word", new Dictionary<string, object?>
        {
            ["path"] = replaced,
            ["outputPath"] = cell,
            ["expectedRevision"] = Revision(replaced),
            ["edits"] = new object[] { new { locator = L(2) + "/row/2/cell/2", replacement = new { type = "paragraph", text = "43" } } },
        }));
        var read = Data(await client.CallToolAsync("read", new Dictionary<string, object?> { ["path"] = cell, ["includeRevisions"] = true })).GetProperty("result").GetProperty("items");
        Check(read[0].GetProperty("text").GetString() == "Dear Ada, see Beta and Beta." && read[1].GetProperty("rows")[1].GetProperty("cells")[1].GetProperty("blocks")[0].GetProperty("text").GetString() == "43", "fill, replace and cell edit chain over the SDK");
    }
}
