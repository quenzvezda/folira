using System.Reflection;
using ModelContextProtocol.Server;

namespace Folira;

// Tool sets a server can be started with (serve --toolsets read,render). Fixed at startup:
// only tools of enabled sets are listed and callable, and the server instructions name no
// other tool. Every MCP tool belongs to exactly one set; a tool missing here stops the server.
public static class Toolsets
{
    public const string Read = "read", Write = "write", Native = "native", Render = "render", Support = "support";
    public static readonly string[] All = [Read, Write, Native, Render, Support];

    static readonly Dictionary<string, string> sets = new(StringComparer.Ordinal)
    {
        ["inspect"] = Read,
        ["read"] = Read,
        ["search"] = Read,
        ["find_rows"] = Read,
        ["summarize"] = Read,
        ["compare"] = Read,
        ["workbook_changes"] = Read,
        ["read_word_image"] = Read,
        ["read_workbook_image"] = Read,
        ["create_working_copy"] = Write,
        ["create_workbook"] = Write,
        ["edit_workbook"] = Write,
        ["append_rows"] = Write,
        ["replace_values"] = Write,
        ["create_word"] = Write,
        ["edit_word"] = Write,
        ["replace_word_text"] = Write,
        ["fill_word_template"] = Write,
        ["export_word_markdown"] = Write,
        ["list_checkpoints"] = Write,
        ["restore_checkpoint"] = Write,
        ["delete_checkpoint"] = Write,
        ["read_native_range"] = Native,
        ["recalculate_workbook"] = Native,
        ["restructure_workbook"] = Native,
        ["render_pages"] = Render,
        ["render_range"] = Render,
        ["get_render_artifact"] = Render,
        ["export_pdf"] = Render,
        ["capabilities"] = Support,
        ["report_issue"] = Support,
    };

    public static string Of(string tool) =>
        sets.TryGetValue(tool, out string? set) ? set : throw new InvalidOperationException("Tool " + tool + " belongs to no tool set.");

    // Tool methods of the Tools class in declaration order, with their MCP names.
    public static IEnumerable<(string Name, MethodInfo Method)> Methods() =>
        typeof(Tools).GetMethods(BindingFlags.Public | BindingFlags.Instance)
            .Select(m => (Attribute: m.GetCustomAttribute<McpServerToolAttribute>(), Method: m))
            .Where(m => m.Attribute is not null)
            .Select(m => (m.Attribute!.Name ?? m.Method.Name, m.Method));

    public const string HistoryTool = "workbook_changes";

    // The MCP tools of the enabled sets, bound to one Tools instance. The history tool is listed
    // only while the user keeps a history: without one it could only refuse, in every chat.
    public static IEnumerable<McpServerTool> Create(Tools target, IReadOnlyCollection<string> enabled, bool history = false) =>
        Methods().Where(m => enabled.Contains(Of(m.Name)) && (history || m.Name != HistoryTool)).Select(m => McpServerTool.Create(m.Method, target)).ToArray();
}

// serve/config option --toolsets: a comma-separated subset of Toolsets.All, all by default.
public sealed class ToolsetOptions
{
    public IReadOnlyList<string> Enabled { get; private init; } = Toolsets.All;
    public string[] Arguments { get; private init; } = [];

    static FoliraException Invalid(string detail) => new("invalid_toolsets",
        "Specify --toolsets once as a comma-separated subset of " + string.Join(", ", Toolsets.All) + "; " + detail + ".",
        "Use a value such as read or read,render, or omit --toolsets for all tool sets.");

    // Removes --toolsets from the arguments; the rest is access policy.
    public static ToolsetOptions Parse(string[] args, out string[] rest)
    {
        var remaining = new List<string>();
        string? value = null;
        for (int i = 0; i < args.Length; i++)
        {
            if (args[i] != "--toolsets") { remaining.Add(args[i]); continue; }
            if (value is not null) throw Invalid("it was given twice");
            if (++i >= args.Length) throw Invalid("no value followed it");
            value = args[i];
        }
        rest = remaining.ToArray();
        if (value is null) return new();
        string[] names = value.Split(',', StringSplitOptions.TrimEntries);
        if (names.Any(n => n.Length == 0)) throw Invalid("an empty name was given");
        string[] unknown = names.Where(n => !Toolsets.All.Contains(n, StringComparer.Ordinal)).ToArray();
        if (unknown.Length > 0) throw Invalid("unknown " + string.Join(", ", unknown.Select(n => "\"" + (n.Length > 32 ? n[..32] + "..." : n) + "\"")));
        string[] enabled = Toolsets.All.Where(names.Contains).ToArray();
        return new() { Enabled = enabled, Arguments = ["--toolsets", string.Join(",", enabled)] };
    }
}
