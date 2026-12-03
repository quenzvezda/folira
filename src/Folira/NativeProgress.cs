using ModelContextProtocol;

namespace Folira;

// Coarse progress for tools whose native Office work can take up to 90 seconds. A tool opens
// a scope with the caller's reporter for its own asynchronous flow; native stages then report
// a short message. Each report carries an increasing step number and no total, because stages
// are skipped when Excel is already running or a cached PDF is reused. The SDK forwards reports
// only when the request carried a progress token. Reporting never changes a result or a timeout.
internal static class NativeProgress
{
    sealed class Scope(IProgress<ProgressNotificationValue> reporter) : IDisposable
    {
        int step;
        volatile bool ended;

        public void Report(string stage)
        {
            // Work that outlives its request (a timed-out worker) must not report afterwards.
            if (ended) return;
            try { reporter.Report(new ProgressNotificationValue { Progress = Interlocked.Increment(ref step), Message = stage }); }
            catch (Exception) { } // progress is advisory; a failed notification never fails the tool
        }

        public void Dispose() => ended = true;
    }

    static readonly AsyncLocal<Scope?> current = new();

    // Call at the start of an async tool method (or WriteGuard): the scope then flows into the
    // native calls made by that request and ends when the returned value is disposed.
    public static IDisposable? Begin(IProgress<ProgressNotificationValue>? reporter)
    {
        if (reporter is null) return null;
        var scope = new Scope(reporter);
        current.Value = scope;
        return scope;
    }

    public static void Report(string stage) => current.Value?.Report(stage);
}
