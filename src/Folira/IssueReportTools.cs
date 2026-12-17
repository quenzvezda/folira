using System.ComponentModel;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace Folira;

// Reporting state of one Tools instance. In-process verification leaves it unconfigured.
public sealed class IssueReporting(IssueReportStore? store, string? disabledBy, IssueReportOptions? options)
{
    public static readonly IssueReporting NotConfigured = new(null, "not configured in this process", null);
    public IssueReportStore? Store { get; } = store;

    public object State => Store is not null ? Store.State : new
    {
        state = "disabled",
        disabledBy,
        directory = options?.Directory,
        privacy = options is null ? null : IssueReportStore.PrivacyName(options.Privacy),
        warning = options?.Warning,
        upload = "never; local files only",
    };

    // The capabilities view: the state without its fixed caps/upload policy (docs/TOOLS.md)
    // and without empty fields.
    public System.Text.Json.Nodes.JsonObject BriefState
    {
        get
        {
            var state = System.Text.Json.JsonSerializer.SerializeToNode(State)!.AsObject();
            state.Remove("caps");
            state.Remove("upload");
            foreach (var key in state.Where(p => p.Value is null).Select(p => p.Key).ToArray())
                state.Remove(key);
            if (state["stored"] is System.Text.Json.Nodes.JsonObject stored && stored["error"] is null)
                stored.Remove("error");
            return state;
        }
    }

    public static IssueReporting Create(IssueReportOptions options, FilePolicy policy)
    {
        if (!options.Enabled) return new(null, options.DisabledBy, options);
        // Tools treat the reports directory like other server-owned locations, not as a document path.
        try { policy.RegisterInternal(FilePolicy.Canonical(options.Directory!)); } catch { }
        return new(new IssueReportStore(options.Directory!, options.Privacy, policy), null, options);
    }

    // The single automatic hook: every tools/call passes through this SDK filter. Recording
    // starts after the result exists and never alters or delays the returned result.
    public McpRequestFilter<CallToolRequestParams, CallToolResult> Filter() => next => async (request, cancellationToken) =>
    {
        var store = Store;
        if (store is null) return await next(request, cancellationToken);
        var trace = CallTrace.Begin();
        CallToolResult result;
        try
        {
            result = await next(request, cancellationToken);
        }
        catch (Exception e)
        {
            Observe(store, request, null, e, trace);
            throw;
        }
        Observe(store, request, result, null, trace);
        return result;
    };

    static void Observe(IssueReportStore store, RequestContext<CallToolRequestParams> request, CallToolResult? result, Exception? thrown, CallTrace trace)
    {
        try
        {
            if (thrown is null && result?.IsError != true) return;
            var client = request.Server?.ClientInfo;
            store.Observe(request.Params?.Name ?? "", request.Params?.Arguments, result, thrown, client?.Name, client?.Version, trace);
        }
        catch { store.CountFailure(); }
    }
}

public partial class Tools
{
    internal IssueReporting Reporting { get; set; } = IssueReporting.NotConfigured;

    [McpServerTool(Name = "report_issue", Title = "Report a Folira issue",
        ReadOnly = false, Destructive = false, Idempotent = false, OpenWorld = false)]
    [Description("Record a Folira problem locally for its maintainer; never uploaded. Call at most once per distinct problem, after finishing or abandoning the affected step, and not for your own argument mistakes. Failed calls are already logged; add intent, expected vs actual and workaround.")]
    public CallToolResult ReportIssue(
        [ReportCategories] string category,
        [Description("What you were trying to do.")] string attempted,
        string? expected = null,
        string? actual = null,
        string? workaround = null,
        string? details = null,
        string? relatedTool = null,
        string? relatedRequestId = null,
        string? documentPath = null,
        [Description("Optional short formula or text excerpt (max 500 chars).")] string? snippet = null,
        McpServer? server = null)
    {
        string id = Guid.NewGuid().ToString("N");
        try
        {
            var store = Reporting.Store;
            if (store is null)
                return Contract.Result(id, new { recorded = false, reason = "reporting_disabled", note = "Issue reporting is disabled for this server; nothing was stored.", reporting = Reporting.State });
            var issue = new AgentIssue(category, attempted, expected, actual, workaround, details, relatedTool, relatedRequestId, documentPath, snippet);
            object outcome;
            try { outcome = store.RecordAgent(issue, id, server?.ClientInfo?.Name, server?.ClientInfo?.Version); }
            catch (Exception e) when (e is not ArgumentException)
            {
                store.CountFailure();
                outcome = new { recorded = false, reason = "write_failed", note = "The report could not be stored locally; continue the task." };
            }
            return Contract.Result(id, outcome);
        }
        catch (Exception e) { return Contract.Result(id, error: e); }
    }
}
