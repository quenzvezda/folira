using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Threading.Channels;

namespace Folira;

// Local issue reports: an automatic failure log plus agent-written reports from report_issue.
// Reports stay on this computer; nothing here performs network access.
public enum ReportPrivacy { Dogfood, Strict }

public sealed class IssueReportOptions
{
    public const string DisableVariable = "FOLIRA_REPORTS";
    public const string DirectoryVariable = "FOLIRA_REPORTS_DIR";
    public bool Enabled { get; private init; } = true;
    public string? DisabledBy { get; private init; }
    public string? Warning { get; private init; }
    public string? Directory { get; private init; } = DefaultDirectory;
    public ReportPrivacy Privacy { get; private init; }
    public string[] Arguments { get; private init; } = [];

    public static string DefaultDirectory =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Folira", "reports");

    static bool DisabledByEnvironment =>
        Environment.GetEnvironmentVariable(DisableVariable)?.Trim().ToLowerInvariant() is "off" or "0" or "false";

    // Removes report options from serve arguments; the rest is access policy.
    public static IssueReportOptions Parse(string[] args, out string[] rest)
    {
        bool noReports = false;
        string? directory = null, privacy = null;
        var remaining = new List<string>();
        for (int i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--no-reports":
                    noReports = true;
                    break;
                case "--reports-dir":
                    if (directory is not null || ++i >= args.Length)
                        throw new FoliraException("invalid_reports_option", "Specify --reports-dir once with an absolute local directory.", "Use a value such as D:\\FoliraReports, or omit it for the default directory.");
                    directory = FilePolicy.Canonical(args[i]);
                    break;
                case "--report-privacy":
                    if (privacy is not null || ++i >= args.Length || args[i] is not ("dogfood" or "strict"))
                        throw new FoliraException("invalid_reports_option", "Specify --report-privacy once as dogfood or strict.", "Use --report-privacy strict to keep paths and argument values out of reports.");
                    privacy = args[i];
                    break;
                default:
                    remaining.Add(args[i]);
                    break;
            }
        }
        rest = remaining.ToArray();
        var arguments = new List<string>();
        if (noReports) arguments.Add("--no-reports");
        if (directory is not null) arguments.AddRange(["--reports-dir", directory]);
        if (privacy is not null) arguments.AddRange(["--report-privacy", privacy]);
        string? disabledBy = noReports ? "--no-reports" : DisabledByEnvironment ? DisableVariable : null, warning = null;
        // An unusable environment variable never stops the server: it is ignored while reporting
        // is off and otherwise disables reporting with a warning.
        bool invalidVariable = false;
        string? variableDirectory = directory is null ? Environment.GetEnvironmentVariable(DirectoryVariable) : null;
        if (!string.IsNullOrWhiteSpace(variableDirectory))
        {
            try { directory = FilePolicy.Canonical(variableDirectory); }
            catch (Exception e)
            {
                invalidVariable = true;
                if (disabledBy is null)
                {
                    disabledBy = "invalid " + DirectoryVariable;
                    warning = $"Issue reporting is disabled: {DirectoryVariable} is not a usable absolute local directory ({(e is FoliraException f ? f.Code : e.GetType().Name)}).";
                }
            }
        }
        return new()
        {
            Enabled = disabledBy is null,
            DisabledBy = disabledBy,
            Warning = warning,
            Directory = directory ?? (invalidVariable ? null : DefaultDirectory),
            Privacy = privacy == "strict" ? ReportPrivacy.Strict : ReportPrivacy.Dogfood,
            Arguments = arguments.ToArray(),
        };
    }

    // CLI commands accept --dir; otherwise they use the same directory as serve.
    public static string ResolveDirectory(string? explicitDirectory)
    {
        if (explicitDirectory is not null) return FilePolicy.Canonical(explicitDirectory);
        string? variable = Environment.GetEnvironmentVariable(DirectoryVariable);
        return string.IsNullOrWhiteSpace(variable) ? DefaultDirectory : FilePolicy.Canonical(variable);
    }
}

public static class ReportKinds
{
    public const string Caller = "caller";
    public const string Product = "product";
    public const string Unclassified = "unclassified";

    // Refusals caused by the request or its environment rather than by a Folira limit.
    static readonly HashSet<string> caller = new(StringComparer.Ordinal)
    {
        "invalid_input", "invalid_path", "file_not_found", "access_denied", "out_of_root", "internal_path",
        "stale_revision", "source_changed", "output_exists", "overwrite_required", "conflicting_edits",
        "not_checkpoint", "not_regular_file", "delete_refused", "sheet_not_found", "page_out_of_range",
        "invalid_cursor", "continuation_expired", "conversion_changed", "history_off", "history_unavailable",
        "artifact_unavailable", "stale_artifact", "artifact_changed", "cancelled", "native_cancelled",
        "roots_required", "invalid_root", "invalid_source_limit", "invalid_toolsets",
    };

    // Unsupported content, limits, unavailable or failed backends and recovery states.
    static readonly HashSet<string> product = new(StringComparer.Ordinal)
    {
        "unsupported_container", "password_protected", "conversion_refused", "unsupported_format", "unsupported_edit", "unsupported_native_content", "unsupported_path_formula",
        "unsupported_relative_link", "unsupported_structure", "unsupported_volume", "external_relationship",
        "reparse_point", "offline_file", "file_busy", "sheet_not_visible",
        "selection_limit", "item_limit", "output_limit", "scan_limit", "part_limit", "source_limit", "image_limit",
        "image_dimensions", "pdf_limit", "render_cache_limit", "invalid_document", "invalid_pdf",
        "unexpected_page_count", "date_serial_out_of_range",
        "backend_unavailable", "office_busy", "native_busy", "activation_failed", "native_failed", "native_timeout",
        "native_cleanup_delayed", "worker_failed", "worker_protocol_failed", "cleanup_failed", "cleanup_unknown",
        "ownership_mismatch", "operation_failed", "invalid_cache",
        "write_recovery_required", "delete_unconfirmed",
    };

    public static string Classify(string? code) =>
        code is null ? Unclassified : caller.Contains(code) ? Caller : product.Contains(code) ? Product : Unclassified;

    // Appended to the action of product-limit errors only while a serve process records reports.
    public const string HintText = " If this limit blocks the task, report_issue can record it.";
    internal static volatile bool HintEnabled;
    public static string Hint(string code) => HintEnabled && Classify(code) == Product ? HintText : "";
}

// Revisions computed by source leases during one tool call, so a failure report can name the
// document revision without hashing again. Begun by the reporting filter only.
internal sealed class CallTrace
{
    static readonly AsyncLocal<CallTrace?> current = new();
    readonly List<(string Path, string Revision, long Bytes)> sources = [];

    internal static CallTrace Begin()
    {
        var trace = new CallTrace();
        current.Value = trace;
        return trace;
    }

    internal static void Note(string path, string revision, long bytes)
    {
        var trace = current.Value;
        if (trace is null) return;
        lock (trace.sources)
            if (trace.sources.Count < 8) trace.sources.Add((path, revision, bytes));
    }

    internal (string Revision, long Bytes)? Find(string path)
    {
        lock (sources)
            foreach (var source in sources)
                if (source.Path.Equals(path, StringComparison.OrdinalIgnoreCase)) return (source.Revision, source.Bytes);
        return null;
    }
}

public sealed record AgentIssue(string Category, string Attempted, string? Expected, string? Actual, string? Workaround,
    string? Details, string? RelatedTool, string? RelatedRequestId, string? DocumentPath, string? Snippet);

public sealed class IssueReportStore : IDisposable
{
    public const int SchemaVersion = 1;
    public const int DefaultMaxReportBytes = 32_768;
    public const int DefaultMaxFiles = 500;
    public const long DefaultMaxTotalBytes = 16_000_000;
    public const int MaxAgentReportsPerProcess = 50;
    const int MaxDedupEntries = 1000;
    const int QueueCapacity = 128;

    public static readonly string[] Categories = AllowedValueSets.Values(new ReportCategoriesAttribute());
    internal static readonly JsonSerializerOptions FileJson = new() { WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    static readonly Regex fileName = new(@"^[0-9]{8}T[0-9]{9}Z-[0-9a-f]{12}\.json$", RegexOptions.CultureInvariant);
    public static bool IsReportFile(string name) => fileName.IsMatch(name);

    public string Directory { get; }
    public ReportPrivacy Privacy { get; }
    public int MaxReportBytes { get; }
    public int MaxFiles { get; }
    public long MaxTotalBytes { get; }
    internal Action? BeforeWrite { get; set; }

    readonly FilePolicy? policy;
    readonly object gate = new();
    readonly Dictionary<string, (string Name, JsonObject Report)> seen = new(StringComparer.Ordinal);
    readonly Channel<Pending> queue = Channel.CreateBounded<Pending>(new BoundedChannelOptions(QueueCapacity) { SingleReader = true });
    readonly Task worker;
    long recorded, deduplicated, dropped, failures, pruned, agentReports, pending;

    sealed record Pending(DateTime Time, string Tool, JsonObject Arguments, List<(string Key, string Value)> Paths, string? Text,
        Exception? Thrown, string? ClientName, string? ClientVersion, CallTrace? Trace);

    public IssueReportStore(string directory, ReportPrivacy privacy, FilePolicy? policy,
        int maxReportBytes = DefaultMaxReportBytes, int maxFiles = DefaultMaxFiles, long maxTotalBytes = DefaultMaxTotalBytes)
    {
        Directory = directory;
        Privacy = privacy;
        this.policy = policy;
        MaxReportBytes = maxReportBytes;
        MaxFiles = maxFiles;
        MaxTotalBytes = maxTotalBytes;
        worker = Task.Run(Drain);
    }

    public object State
    {
        get
        {
            int files = 0;
            long bytes = 0;
            string? storedError = null;
            try
            {
                foreach (var file in ReportFiles(Directory)) { files++; bytes += file.Length; }
            }
            catch (Exception e) { storedError = e.GetType().Name; }
            return new
            {
                state = "enabled",
                directory = Directory,
                privacy = PrivacyName(Privacy),
                stored = new { files, bytes, error = storedError },
                process = new
                {
                    recorded = Interlocked.Read(ref recorded),
                    deduplicated = Interlocked.Read(ref deduplicated),
                    agentReports = Interlocked.Read(ref agentReports),
                    pruned = Interlocked.Read(ref pruned),
                    dropped = Interlocked.Read(ref dropped),
                    reportingFailures = Interlocked.Read(ref failures),
                },
                caps = new { reportBytes = MaxReportBytes, files = MaxFiles, totalBytes = MaxTotalBytes, agentReportsPerProcess = MaxAgentReportsPerProcess },
                upload = "never; local files only",
            };
        }
    }

    internal long Failures => Interlocked.Read(ref failures);
    internal void CountFailure() => Interlocked.Increment(ref failures);

    public static string PrivacyName(ReportPrivacy privacy) => privacy == ReportPrivacy.Strict ? "strict" : "dogfood";

    // Called on the tool-call path after the result exists. Must stay cheap and never throw.
    internal void Observe(string tool, IDictionary<string, JsonElement>? arguments, ModelContextProtocol.Protocol.CallToolResult? result,
        Exception? thrown, string? clientName, string? clientVersion, CallTrace? trace)
    {
        try
        {
            if (thrown is null && result?.IsError != true) return;
            if (thrown is OperationCanceledException) return;
            // Arguments are bounded here, while the request is alive, so a queued record never
            // holds a full copy of a large request.
            var bounded = Arguments(arguments);
            var paths = PathArguments(arguments);
            string? text = result?.Content.OfType<ModelContextProtocol.Protocol.TextContentBlock>().FirstOrDefault()?.Text;
            Interlocked.Increment(ref pending);
            if (!queue.Writer.TryWrite(new(DateTime.UtcNow, tool, bounded, paths, text, thrown, clientName, clientVersion, trace)))
            {
                Interlocked.Decrement(ref pending);
                Interlocked.Increment(ref dropped);
            }
        }
        catch { Interlocked.Increment(ref failures); }
    }

    async Task Drain()
    {
        await foreach (var item in queue.Reader.ReadAllAsync())
        {
            try { RecordAutomatic(item); }
            catch { Interlocked.Increment(ref failures); }
            finally { Interlocked.Decrement(ref pending); }
        }
    }

    // Waits until queued automatic records are written (tests and shutdown).
    public async Task<bool> FlushAsync(TimeSpan timeout)
    {
        var deadline = DateTime.UtcNow + timeout;
        while (Interlocked.Read(ref pending) > 0)
        {
            if (DateTime.UtcNow > deadline) return false;
            await Task.Delay(5);
        }
        return true;
    }

    public void Dispose()
    {
        queue.Writer.TryComplete();
        try { worker.Wait(TimeSpan.FromSeconds(2)); } catch { }
    }

    void RecordAutomatic(Pending item)
    {
        var (requestId, code, message, action) = ParseFailure(item);
        var documents = Documents(item.Paths, item.Trace, out string? identity);
        string key = string.Join("\n", item.Tool, code, message, identity ?? "");
        string time = Stamp(item.Time);
        lock (gate)
        {
            if (seen.TryGetValue(key, out var previous))
            {
                var report = previous.Report;
                long count = report["count"]!.GetValue<long>() + 1;
                report["count"] = count;
                report["lastSeenUtc"] = time;
                report["call"]!["lastRequestId"] = requestId;
                string name = previous.Name;
                if (!Rewrite(name, report))
                {
                    name = Create(report, item.Time);
                    seen[key] = (name, report);
                }
                Interlocked.Increment(ref deduplicated);
                return;
            }
            var created = new JsonObject
            {
                ["schemaVersion"] = SchemaVersion,
                ["source"] = "auto",
                ["privacy"] = PrivacyName(Privacy),
                ["firstSeenUtc"] = time,
                ["lastSeenUtc"] = time,
                ["count"] = 1L,
                ["folira"] = new JsonObject { ["version"] = Diagnostics.Version },
                ["client"] = Client(item.ClientName, item.ClientVersion),
                ["office"] = OfficeRegistration(),
                ["call"] = new JsonObject
                {
                    ["tool"] = Cut(item.Tool, 128),
                    ["requestId"] = requestId,
                    ["lastRequestId"] = requestId,
                    ["arguments"] = item.Arguments,
                },
                ["error"] = new JsonObject
                {
                    ["code"] = code,
                    ["kind"] = ReportKinds.Classify(code),
                    ["message"] = message,
                    ["action"] = action,
                },
                ["documents"] = documents,
            };
            string file = Create(created, item.Time);
            if (seen.Count < MaxDedupEntries) seen[key] = (file, created);
            Interlocked.Increment(ref recorded);
        }
    }

    (string? RequestId, string Code, string Message, string? Action) ParseFailure(Pending item)
    {
        if (item.Thrown is not null)
        {
            string code = item.Thrown is ModelContextProtocol.McpProtocolException ? "protocol_error" : "unhandled_exception";
            string message = Privacy == ReportPrivacy.Strict ? item.Thrown.GetType().Name : Cut(item.Thrown.Message, 500);
            return (null, code, message, null);
        }
        try
        {
            using var document = JsonDocument.Parse(item.Text ?? "");
            var root = document.RootElement;
            var error = root.GetProperty("error");
            string? requestId = root.TryGetProperty("requestId", out var id) ? Cut(id.GetString() ?? "", 64) : null;
            string code = Cut(error.GetProperty("code").GetString() ?? "unknown", 64);
            // Error messages and actions can quote document text (header cells, stored values,
            // placeholder names), so strict privacy keeps only the code.
            if (Privacy == ReportPrivacy.Strict)
                return (requestId, code, OmittedText, null);
            return (requestId, code,
                Cut(error.TryGetProperty("message", out var message) ? message.GetString() ?? "" : "", 1000),
                error.TryGetProperty("action", out var action) ? Cut(WithoutHint(action.GetString() ?? ""), 1000) : null);
        }
        catch
        {
            // Failures produced outside the Folira envelope, such as SDK argument binding.
            string text = Privacy == ReportPrivacy.Strict ? "[omitted: unstructured error text in strict privacy]" : Cut(item.Text ?? "", 500);
            return (null, "tool_invocation_failed", text, null);
        }
    }

    const string OmittedText = "[omitted: error text in strict privacy]";

    static string WithoutHint(string action) =>
        action.EndsWith(ReportKinds.HintText, StringComparison.Ordinal) ? action[..^ReportKinds.HintText.Length] : action;

    sealed class Budget
    {
        public int Nodes = 2000;
        public int Characters = 16_000;
    }

    JsonObject Arguments(IDictionary<string, JsonElement>? arguments)
    {
        var node = new JsonObject();
        if (arguments is null) return node;
        var budget = new Budget();
        foreach (var pair in arguments.Take(64))
            node[Cut(pair.Key, 128)] = Privacy == ReportPrivacy.Strict ? Shape(pair.Value) : Bound(pair.Value, 0, budget);
        if (arguments.Count > 64) node["..."] = $"[truncated {arguments.Count - 64} more arguments]";
        return node;
    }

    static JsonNode? Bound(JsonElement value, int depth, Budget budget)
    {
        if (--budget.Nodes < 0 || budget.Characters <= 0) return "[omitted: argument budget]";
        if (depth > 8) return "[omitted: depth limit]";
        switch (value.ValueKind)
        {
            case JsonValueKind.String:
                {
                    string text = Cut(value.GetString() ?? "", Math.Min(512, budget.Characters));
                    budget.Characters -= text.Length;
                    return text;
                }
            case JsonValueKind.Number:
            case JsonValueKind.True:
            case JsonValueKind.False: return JsonNode.Parse(value.GetRawText());
            case JsonValueKind.Array:
                {
                    var array = new JsonArray();
                    int length = value.GetArrayLength(), index = 0;
                    foreach (var item in value.EnumerateArray())
                    {
                        if (index++ == 32) { array.Add($"[truncated {length - 32} more items]"); break; }
                        array.Add(Bound(item, depth + 1, budget));
                    }
                    return array;
                }
            case JsonValueKind.Object:
                {
                    var node = new JsonObject();
                    int index = 0;
                    foreach (var property in value.EnumerateObject())
                    {
                        if (index++ == 64) { node["..."] = "[truncated further properties]"; break; }
                        node[Cut(property.Name, 128)] = Bound(property.Value, depth + 1, budget);
                    }
                    return node;
                }
            default: return null;
        }
    }

    // Strict privacy keeps the top-level argument kinds but no values. Property names inside
    // objects can be document text (template placeholders, header names), so objects keep
    // only their property count.
    static JsonNode? Shape(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.String => $"[string:{value.GetString()?.Length ?? 0}]",
        JsonValueKind.Number => "[number]",
        JsonValueKind.True or JsonValueKind.False => "[boolean]",
        JsonValueKind.Array => $"[array:{value.GetArrayLength()}]",
        JsonValueKind.Object => $"[object:{value.EnumerateObject().Count()}]",
        _ => null,
    };

    // Cheap traits of documents named by path arguments: no opening, parsing or hashing.
    static List<(string Key, string Value)> PathArguments(IDictionary<string, JsonElement>? arguments)
    {
        var paths = new List<(string, string)>();
        if (arguments is null) return paths;
        foreach (var pair in arguments)
        {
            if (paths.Count == 4) break;
            if (!pair.Key.Contains("path", StringComparison.OrdinalIgnoreCase) || pair.Value.ValueKind != JsonValueKind.String) continue;
            string value = pair.Value.GetString() ?? "";
            if (value.Length <= 300 && Regex.IsMatch(value, @"^[A-Za-z]:[\\/]")) paths.Add((Cut(pair.Key, 128), value));
        }
        return paths;
    }

    JsonArray Documents(List<(string Key, string Value)> paths, CallTrace? trace, out string? identity)
    {
        identity = null;
        var documents = new JsonArray();
        foreach (var (key, value) in paths)
        {
            var document = Document(key, value, trace);
            identity ??= document.Identity;
            documents.Add(document.Node);
        }
        return documents;
    }

    (JsonObject Node, string? Identity) Document(string argument, string value, CallTrace? trace)
    {
        var node = new JsonObject { ["argument"] = argument };
        if (Privacy == ReportPrivacy.Dogfood) node["path"] = Cut(value, 300);
        string extension = Path.GetExtension(value.Length > 300 ? "" : value).ToLowerInvariant();
        node["extension"] = Cut(extension, 16);
        string canonical;
        try
        {
            if (policy is null) throw new InvalidOperationException();
            canonical = policy.Authorize(value);
        }
        catch
        {
            node["authorized"] = false;
            return (node, null);
        }
        node["authorized"] = true;
        var known = trace?.Find(canonical);
        if (known is not null)
        {
            node["bytes"] = known.Value.Bytes;
            node["revision"] = known.Value.Revision;
            return (node, known.Value.Revision);
        }
        try
        {
            var info = new FileInfo(canonical);
            if (info.Exists) node["bytes"] = info.Length;
            else node["exists"] = System.IO.Directory.Exists(canonical) ? "directory" : "absent";
        }
        catch { node["exists"] = "unknown"; }
        node["revision"] = null;
        return (node, canonical.ToLowerInvariant());
    }

    static JsonNode? Client(string? name, string? version) =>
        name is null && version is null ? null : new JsonObject { ["name"] = Cut(name ?? "", 128), ["version"] = Cut(version ?? "", 64) };

    // Registration only; Office is never started for a report.
    static readonly Lazy<(string Excel, string Word)> officeRegistration = new(() =>
    {
        if (Environment.GetEnvironmentVariable("FOLIRA_DISABLE_OFFICE") == "1") return ("disabled", "disabled");
        static string State(string progId) => Type.GetTypeFromProgID(progId) is null ? "unavailable" : "detected";
        return (State("Excel.Application"), State("Word.Application"));
    });

    static JsonObject OfficeRegistration()
    {
        var (excel, word) = officeRegistration.Value;
        return new JsonObject { ["excel"] = excel, ["word"] = word, ["scope"] = "registration only; not activated for reporting" };
    }

    public object RecordAgent(AgentIssue issue, string requestId, string? clientName = null, string? clientVersion = null)
    {
        if (!Categories.Contains(issue.Category))
            throw new InputException("category must be one of " + string.Join(", ", Categories) + ".");
        if (string.IsNullOrWhiteSpace(issue.Attempted))
            throw new InputException("attempted is required: say what you tried to do.");
        if (Interlocked.Increment(ref agentReports) > MaxAgentReportsPerProcess)
        {
            Interlocked.Decrement(ref agentReports);
            return new { recorded = false, reason = "agent_report_limit", note = $"At most {MaxAgentReportsPerProcess} agent reports are stored per server process; nothing was stored." };
        }
        var truncated = new List<string>();
        var omitted = new List<string>();
        JsonNode? Field(string name, string? value, int max)
        {
            if (value is null) return null;
            if (value.Length > max) truncated.Add(name);
            return Cut(value, max);
        }
        var agent = new JsonObject
        {
            ["category"] = issue.Category,
            ["attempted"] = Field("attempted", issue.Attempted, 1000),
            ["expected"] = Field("expected", issue.Expected, 1000),
            ["actual"] = Field("actual", issue.Actual, 1000),
            ["workaround"] = Field("workaround", issue.Workaround, 1000),
            ["details"] = Field("details", issue.Details, 4000),
            ["relatedTool"] = Field("relatedTool", issue.RelatedTool, 64),
            ["relatedRequestId"] = Field("relatedRequestId", issue.RelatedRequestId, 64),
        };
        if (Privacy == ReportPrivacy.Strict)
        {
            if (issue.Snippet is not null) omitted.Add("snippet");
            if (issue.DocumentPath is not null) omitted.Add("documentPath");
        }
        else
        {
            agent["snippet"] = Field("snippet", issue.Snippet, 500);
            agent["documentPath"] = Field("documentPath", issue.DocumentPath, 300);
        }
        var documents = new JsonArray();
        if (issue.DocumentPath is not null && Regex.IsMatch(issue.DocumentPath, @"^[A-Za-z]:[\\/]"))
            documents.Add(Document("documentPath", issue.DocumentPath, null).Node);
        DateTime now = DateTime.UtcNow;
        var report = new JsonObject
        {
            ["schemaVersion"] = SchemaVersion,
            ["source"] = "agent",
            ["privacy"] = PrivacyName(Privacy),
            ["firstSeenUtc"] = Stamp(now),
            ["lastSeenUtc"] = Stamp(now),
            ["count"] = 1L,
            ["folira"] = new JsonObject { ["version"] = Diagnostics.Version },
            ["client"] = Client(clientName, clientVersion),
            ["office"] = OfficeRegistration(),
            ["call"] = new JsonObject { ["tool"] = "report_issue", ["requestId"] = requestId },
            ["agent"] = agent,
            ["documents"] = documents,
            ["truncatedFields"] = new JsonArray(truncated.Select(t => (JsonNode?)t).ToArray()),
            ["omittedByPrivacy"] = new JsonArray(omitted.Select(t => (JsonNode?)t).ToArray()),
        };
        string name;
        try
        {
            lock (gate) name = Create(report, now);
        }
        catch
        {
            Interlocked.Decrement(ref agentReports);
            throw;
        }
        return new
        {
            recorded = true,
            reportId = Path.GetFileNameWithoutExtension(name),
            privacy = PrivacyName(Privacy),
            truncatedFields = truncated,
            omittedByPrivacy = omitted,
            note = "Stored locally for the maintainer; never uploaded.",
        };
    }

    // Writes a new report file; exclusive creation, so concurrent servers never share a file.
    string Create(JsonObject report, DateTime time)
    {
        BeforeWrite?.Invoke();
        EnsureDirectory();
        byte[] bytes = Fit(report);
        for (int attempt = 0; ; attempt++)
        {
            string name = time.ToString("yyyyMMdd'T'HHmmssfff'Z'", System.Globalization.CultureInfo.InvariantCulture)
                + "-" + Guid.NewGuid().ToString("N")[..12] + ".json";
            string path = Path.Combine(Directory, name);
            try
            {
                using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                    stream.Write(bytes);
            }
            catch (IOException) when (attempt < 2 && File.Exists(path)) { continue; }
            Prune(name);
            return name;
        }
    }

    // Rewrites a deduplicated record in place; false when the file is gone (pruned or cleared).
    bool Rewrite(string name, JsonObject report)
    {
        BeforeWrite?.Invoke();
        string path = Path.Combine(Directory, name);
        var info = new FileInfo(path);
        if (!info.Exists) return false;
        if ((info.Attributes & FileAttributes.ReparsePoint) != 0) throw new IOException("Report file is a reparse point");
        byte[] bytes = Fit(report);
        using (var stream = new FileStream(path, FileMode.Truncate, FileAccess.Write, FileShare.None))
            stream.Write(bytes);
        return true;
    }

    void EnsureDirectory()
    {
        var info = System.IO.Directory.CreateDirectory(Directory);
        if ((info.Attributes & FileAttributes.ReparsePoint) != 0) throw new IOException("Reports directory is a reparse point");
    }

    byte[] Fit(JsonObject report)
    {
        byte[] bytes = Encoding.UTF8.GetBytes(report.ToJsonString(FileJson));
        if (bytes.Length <= MaxReportBytes) return bytes;
        if (report["call"] is JsonObject call && call.ContainsKey("arguments"))
            call["arguments"] = "[omitted: report size cap]";
        if (report["agent"] is JsonObject agent && agent["details"] is not null)
            agent["details"] = "[omitted: report size cap]";
        bytes = Encoding.UTF8.GetBytes(report.ToJsonString(FileJson));
        if (bytes.Length > MaxReportBytes) throw new InvalidDataException("Report exceeds the size cap");
        return bytes;
    }

    // Oldest-first pruning by last write time; only names matching the report pattern.
    void Prune(string keep)
    {
        var files = ReportFiles(Directory).OrderBy(f => f.LastWriteTimeUtc).ThenBy(f => f.Name, StringComparer.Ordinal).ToArray();
        int count = files.Length;
        long total = files.Sum(f => f.Length);
        foreach (var file in files)
        {
            if (count <= MaxFiles && total <= MaxTotalBytes) break;
            if (file.Name == keep) continue;
            try
            {
                long length = file.Length;
                file.Delete();
                count--;
                total -= length;
                Interlocked.Increment(ref pruned);
            }
            catch { Interlocked.Increment(ref failures); }
        }
    }

    public static List<FileInfo> ReportFiles(string directory)
    {
        var info = new DirectoryInfo(directory);
        if (!info.Exists) return [];
        return info.EnumerateFiles("*.json", SearchOption.TopDirectoryOnly)
            .Where(f => IsReportFile(f.Name) && (f.Attributes & FileAttributes.ReparsePoint) == 0)
            .ToList();
    }

    static string Stamp(DateTime time) => time.ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", System.Globalization.CultureInfo.InvariantCulture);

    public static string Cut(string value, int max)
    {
        if (value.Length <= max) return value;
        int keep = char.IsHighSurrogate(value[max - 1]) ? max - 1 : max;
        return value[..keep] + $"...[truncated {value.Length - keep} chars]";
    }
}
