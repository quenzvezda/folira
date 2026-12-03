using ModelContextProtocol.Client;

namespace Folira;

public static partial class ExcelEditingVerification
{
    static readonly string[] editingTools = ["edit_workbook", "append_rows", "replace_values"];

    static async Task ProtocolChecks(string directory)
    {
        var start = Office.StartInfo("serve", "--root", directory);
        await using var client = await McpClient.CreateAsync(new DirectStdioTransport(new StdioClientTransportOptions
        {
            Name = "Folira excel editing verification",
            Command = start.FileName,
            Arguments = start.ArgumentList.ToArray(),
            EnvironmentVariables = new Dictionary<string, string?> { ["FOLIRA_DISABLE_OFFICE"] = "1" },
            ShutdownTimeout = TimeSpan.FromSeconds(10)
        }));
        var tools = await client.ListToolsAsync();
        foreach (string name in editingTools)
        {
            var tool = tools.Single(t => t.Name == name);
            Check((tool.Description ?? "").Length <= 350, $"SDK discovers {name} with a description of {(tool.Description ?? "").Length} characters (<= 350)");
        }
        string editSchema = tools.Single(t => t.Name == "edit_workbook").JsonSchema.GetRawText();
        Check(new[] { "validations", "conditionalFormats", "hyperlinks", "comparison", "colors" }.All(editSchema.Contains), "SDK discovers the validation, conditional-format and hyperlink inputs of edit_workbook");
        string source = Path.Combine(directory, "rich-values.xlsx");
        var response = await client.CallToolAsync("edit_workbook", new Dictionary<string, object?>
        {
            ["path"] = source,
            ["outputPath"] = Path.Combine(directory, "protocol-edit.xlsx"),
            ["expectedRevision"] = Revision(source),
            ["changes"] = new { sheets = new[] { new { name = "Data", cells = new[] { new { address = "C4", number = 31 } } } } }
        });
        Check(Data(response).GetProperty("notes").GetArrayLength() > 0 && Cells(Path.Combine(directory, "protocol-edit.xlsx"), "Data", "C4")["C4"].Value == "31",
            "official SDK edit of an Excel-like workbook returns carried-content notes");
    }
}
