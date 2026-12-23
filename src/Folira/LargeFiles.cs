using System.Collections.Concurrent;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// How a tool uses its source file, which decides the hard size ceiling and how the user is asked.
// Read: a direct read tool streams it. Process: it is copied and loaded, possibly by Office
// (write, native, render and export tools, Office conversion of binary .xls/.xlsb/.doc, embedded
// images, checkpoints). HTML converted without Office is read.
public enum SourceUse { Read, Process }

// --max-source-bytes is the size up to which files are processed without asking. A larger file,
// up to a hard ceiling per use, is processed only after the user confirmed it through MCP
// elicitation (ConfirmAsync, run by Filter before the tool). The approval is remembered for the
// server's lifetime per path, length and last-write time, so paging and follow-up calls do not
// ask again and a rewritten file asks again; a decline is not remembered. Every synchronous size
// check (Check) still runs on every route: an oversize file that was not approved is refused there.
public sealed class LargeFiles
{
    public const long ReadCeiling = 4_000_000_000, ProcessCeiling = 1_000_000_000;
    internal static readonly TimeSpan QuestionTimeout = TimeSpan.FromMinutes(5);
    public long AskAbove { get; }
    // A configured limit above a ceiling raises that ceiling; verification lowers them.
    internal long HardRead { get; set; }
    internal long HardProcess { get; set; }
    readonly ConcurrentDictionary<string, SourceUse> approved = new(StringComparer.Ordinal);
    readonly ConcurrentDictionary<string, Task<Answer>> asking = new(StringComparer.Ordinal);
    // Questions sent to the client (verification).
    internal long Questions;

    public LargeFiles(long askAbove)
    {
        AskAbove = askAbove;
        HardRead = Math.Max(ReadCeiling, askAbove);
        HardProcess = Math.Max(ProcessCeiling, askAbove);
        // Verification only: FOLIRA_TEST_SOURCE_CEILINGS=<read>,<process> lowers the ceilings of a
        // started server so that small fixtures reach them; it never raises them.
        if (Environment.GetEnvironmentVariable(TestCeilingsVariable)?.Split(',') is [var read, var process]
            && long.TryParse(read, NumberStyles.None, CultureInfo.InvariantCulture, out long r) && long.TryParse(process, NumberStyles.None, CultureInfo.InvariantCulture, out long p))
        {
            HardRead = Math.Max(Math.Min(HardRead, r), askAbove);
            HardProcess = Math.Max(Math.Min(HardProcess, p), askAbove);
        }
    }
    internal const string TestCeilingsVariable = "FOLIRA_TEST_SOURCE_CEILINGS";

    internal long Ceiling(SourceUse use) => use == SourceUse.Read ? HardRead : HardProcess;

    static string Key(string path, long length, DateTime lastWriteUtc) => FormattableString.Invariant($"{path.ToUpperInvariant()}|{length}|{lastWriteUtc.Ticks}");

    static string Megabytes(long bytes) => bytes < 1_000_000
        ? (bytes / 1000d).ToString("0.#", CultureInfo.InvariantCulture) + " KB"
        : (bytes / 1_000_000d).ToString(bytes < 10_000_000 ? "0.#" : "0", CultureInfo.InvariantCulture) + " MB";

    // The synchronous check every source open runs, with the length and last-write time of the
    // held handle.
    internal void Check(string path, FileStream stream, SourceUse use) => Check(path, stream.Length, File.GetLastWriteTimeUtc(stream.SafeFileHandle), use);

    internal void Check(string path, long length, DateTime lastWriteUtc, SourceUse use)
    {
        if (length <= AskAbove) return;
        if (length > Ceiling(use)) throw AboveCeiling(length, use);
        if (approved.TryGetValue(Key(path, length, lastWriteUtc), out var granted) && granted >= use) return;
        throw NotConfirmable(length);
    }

    // Whether a listed file may be hashed without asking (list_checkpoints).
    internal bool Allowed(string path, long length, DateTime lastWriteUtc, SourceUse use)
    {
        try { Check(path, length, lastWriteUtc, use); return true; }
        catch (FoliraException) { return false; }
    }

    FoliraException AboveCeiling(long length, SourceUse use) => new("source_limit",
        FormattableString.Invariant($"File is {length} bytes, above the limit of {Ceiling(use)} bytes for {(use == SourceUse.Read ? "reading" : "tools that copy or load the file")}; Folira does not process larger files, even with confirmation."),
        "Use a smaller file or split it.");

    // (a) No question was possible: the client cannot ask the user, or the check ran outside a client request.
    FoliraException NotConfirmable(long length) => new("source_limit",
        FormattableString.Invariant($"File is {length} bytes, above the configured limit of {AskAbove} bytes; a larger file needs the user's confirmation, which this client cannot ask for."),
        "Use a smaller file or raise --max-source-bytes in the MCP server launch arguments; capabilities shows limits.sourceBytes.");

    // (b) The user answered no or dismissed the question.
    static FoliraException Declined(string name, long length, string answer) => new("source_limit",
        $"The user {answer} processing {name} ({Megabytes(length)}, above the configured size limit).",
        "Do not retry this file unless the user asks you to; use a smaller file.");

    // (c) A question was sent but no answer came: an error or the timeout.
    static FoliraException Unanswered(string name, long length) => new("source_limit",
        $"Folira asked the user to confirm processing {name} ({Megabytes(length)}, above the configured size limit), but got no answer.",
        "Ask the user whether to retry; or use a smaller file or raise --max-source-bytes; capabilities shows limits.sourceBytes.");

    // Form elicitation; a client that declares neither form nor url mode supports form mode.
    internal static bool CanAsk(McpServer? server) =>
        server?.ClientCapabilities?.Elicitation is { } elicitation && (elicitation.Form is not null || elicitation.Url is null);

    internal string Message(string tool, string name, long length, SourceUse use) => use == SourceUse.Read
        ? $"Folira: {name} is {Megabytes(length)}, above this server's limit of {Megabytes(AskAbove)}. {tool} reads the whole file, which may take a long time. Continue?"
        : $"Folira: {name} is {Megabytes(length)}, above this server's limit of {Megabytes(AskAbove)}. {tool} copies and loads the file, possibly in Excel or Word; it may use much memory and disk space and take long. Continue?";

    enum Answer { Accepted, Declined, Dismissed, Unanswered }

    // Asks the user once for an oversize file, before the tool opens it. Files the tool would
    // refuse anyway (unauthorized, missing, another format) are left to the tool's own refusal.
    internal async Task ConfirmAsync(McpServer? server, string tool, string path, SourceUse use, CancellationToken ct)
    {
        var info = new FileInfo(path);
        if (!info.Exists || (info.Attributes & (FileAttributes.Directory | FileAttributes.ReparsePoint)) != 0) return;
        long length = info.Length;
        if (length <= AskAbove) return;
        if (length > Ceiling(use)) throw AboveCeiling(length, use);
        string key = Key(path, length, info.LastWriteTimeUtc);
        if (approved.TryGetValue(key, out var granted) && granted >= use) return;
        if (!CanAsk(server)) throw NotConfirmable(length);
        string name = Path.GetFileName(path);
        // Concurrent calls for the same file and use share one question.
        string question = key + "|" + use;
        var mine = new TaskCompletionSource<Answer>(TaskCreationOptions.RunContinuationsAsynchronously);
        var shared = asking.GetOrAdd(question, mine.Task);
        if (shared == mine.Task)
            _ = AskAsync(server!, Message(tool, name, length, use), key, question, use, mine, ct);
        var answer = await shared.WaitAsync(ct);
        switch (answer)
        {
            case Answer.Accepted: return;
            case Answer.Declined: throw Declined(name, length, "declined");
            case Answer.Dismissed: throw Declined(name, length, "did not confirm");
            default: throw Unanswered(name, length);
        }
    }

    async Task AskAsync(McpServer server, string message, string key, string question, SourceUse use, TaskCompletionSource<Answer> completion, CancellationToken ct)
    {
        var answer = Answer.Unanswered;
        try
        {
            if (approved.TryGetValue(key, out var granted) && granted >= use) { answer = Answer.Accepted; return; }
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(QuestionTimeout);
            Interlocked.Increment(ref Questions);
            var result = await server.ElicitAsync(new ElicitRequestParams
            {
                Message = message,
                RequestedSchema = new ElicitRequestParams.RequestSchema
                {
                    Properties = new Dictionary<string, ElicitRequestParams.PrimitiveSchemaDefinition>
                    {
                        ["proceed"] = new ElicitRequestParams.BooleanSchema { Title = "Process this large file", Description = "Keep checked and submit to let Folira continue; decline to stop.", Default = true },
                    },
                    Required = ["proceed"],
                },
            }, timeout.Token);
            bool proceed = result.Action == "accept" && result.Content is { } content && content.TryGetValue("proceed", out var value) && value.ValueKind == JsonValueKind.True;
            answer = proceed ? Answer.Accepted : result.Action is "accept" or "decline" ? Answer.Declined : Answer.Dismissed;
            if (proceed) approved.AddOrUpdate(key, use, (_, old) => old > use ? old : use);
        }
        catch (Exception) { answer = Answer.Unanswered; }
        finally
        {
            asking.TryRemove(new KeyValuePair<string, Task<Answer>>(question, completion.Task));
            completion.TrySetResult(answer);
        }
    }

    // Verification: forget approvals, as after a server restart.
    internal void ForgetApprovals() => approved.Clear();

    // Source arguments per tool. Read tools on a binary .xls/.xlsb/.doc convert the file, so they
    // process it (Filter asks LegacyConversions.UseOf).
    static readonly Dictionary<string, (SourceUse Use, string[] Arguments)> sources = new(StringComparer.Ordinal)
    {
        ["inspect"] = (SourceUse.Read, ["path"]),
        ["read"] = (SourceUse.Read, ["path"]),
        ["search"] = (SourceUse.Read, ["path"]),
        ["find_rows"] = (SourceUse.Read, ["path"]),
        ["summarize"] = (SourceUse.Read, ["path"]),
        ["compare"] = (SourceUse.Read, ["leftPath", "rightPath"]),
        ["workbook_changes"] = (SourceUse.Read, ["path"]),
        ["read_word_image"] = (SourceUse.Read, ["path"]),
        ["read_workbook_image"] = (SourceUse.Read, ["path"]),
        ["export_word_markdown"] = (SourceUse.Read, ["path"]),
        ["delete_checkpoint"] = (SourceUse.Read, ["path"]),
        ["create_working_copy"] = (SourceUse.Process, ["path"]),
        ["create_workbook"] = (SourceUse.Process, ["templatePath"]),
        ["edit_workbook"] = (SourceUse.Process, ["path"]),
        ["append_rows"] = (SourceUse.Process, ["path"]),
        ["replace_values"] = (SourceUse.Process, ["path"]),
        ["create_word"] = (SourceUse.Process, ["templatePath"]),
        ["edit_word"] = (SourceUse.Process, ["path"]),
        ["replace_word_text"] = (SourceUse.Process, ["path"]),
        ["fill_word_template"] = (SourceUse.Process, ["path"]),
        ["restore_checkpoint"] = (SourceUse.Process, ["checkpointPath"]),
        ["read_native_range"] = (SourceUse.Process, ["path"]),
        ["recalculate_workbook"] = (SourceUse.Process, ["path"]),
        ["restructure_workbook"] = (SourceUse.Process, ["path"]),
        ["render_pages"] = (SourceUse.Process, ["path"]),
        ["render_range"] = (SourceUse.Process, ["path"]),
        ["export_pdf"] = (SourceUse.Process, ["path"]),
    };
    internal static IReadOnlyCollection<string> SourceArgumentNames(string tool) => sources.TryGetValue(tool, out var entry) ? entry.Arguments : [];

    // The source files of a call: its path arguments and, for Word writes, every imagePath.
    internal static List<(string Path, SourceUse Use, bool Image)> Sources(string tool, IDictionary<string, JsonElement>? arguments)
    {
        var found = new List<(string, SourceUse, bool)>();
        if (arguments is null || !sources.TryGetValue(tool, out var entry)) return found;
        foreach (string name in entry.Arguments)
            if (arguments.TryGetValue(name, out var value) && value.ValueKind == JsonValueKind.String && value.GetString() is { Length: > 0 } path)
                found.Add((path, entry.Use, false));
        if (entry.Use == SourceUse.Process)
            foreach (var value in arguments.Values) Images(value, found);
        return found;
    }

    static void Images(JsonElement element, List<(string, SourceUse, bool)> found)
    {
        if (element.ValueKind == JsonValueKind.Array)
            foreach (var item in element.EnumerateArray()) Images(item, found);
        else if (element.ValueKind == JsonValueKind.Object)
            foreach (var property in element.EnumerateObject())
                if (property.Name == "imagePath" && property.Value.ValueKind == JsonValueKind.String && property.Value.GetString() is { Length: > 0 } path) found.Add((path, SourceUse.Process, true));
                else Images(property.Value, found);
    }

    // Runs before every tool call: asks about oversize sources the policy authorizes. A path the
    // policy refuses, or one in a format the tool cannot open, is left to the tool's own refusal.
    public static McpRequestFilter<CallToolRequestParams, CallToolResult> Filter(FilePolicy policy) => next => async (request, cancellationToken) =>
    {
        string tool = request.Params?.Name ?? "";
        try
        {
            foreach (var (path, use, image) in Sources(tool, request.Params?.Arguments))
            {
                string authorized;
                try
                {
                    authorized = policy.Authorize(path);
                    if (!image && !Opens(tool, authorized)) continue;
                }
                catch (Exception) { continue; }
                // A read tool processes a binary .xls/.xlsb/.doc (Office converts a copy); HTML and
                // OpenXML content under those names is read. The first bytes decide.
                await policy.LargeFiles.ConfirmAsync(request.Server, tool, authorized, use == SourceUse.Read && !image ? LegacyConversions.UseOf(authorized) : use, cancellationToken);
            }
        }
        catch (Exception e) { return Contract.Result(Guid.NewGuid().ToString("N"), error: e); }
        return await next(request, cancellationToken);
    };

    static bool Opens(string tool, string path)
    {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        if (tool is "inspect" or "read" or "search" or "find_rows" or "summarize" or "compare" or "workbook_changes" or "read_word_image" or "read_workbook_image" or "export_word_markdown")
        {
            try { _ = ReadFormats.Of(path); return true; }
            catch (FoliraException) { return false; }
        }
        // Images of Word writes are not checked here: any extension, signature checked when embedded.
        return extension is ".xlsx" or ".docx" or ".pdf";
    }
}
