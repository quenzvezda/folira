using System.Diagnostics;
using System.Text;
using System.Threading.Channels;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;

namespace Folira;

// Verification clients launch folira.exe through this transport instead of the SDK's
// StdioClientTransport. On Windows, StdioClientTransport 2.4.0 rewrites every command as
// `cmd.exe /c "<command>" <arguments>`. When the executable path and at least one argument
// contain spaces, the command line holds more than two quote characters, so cmd.exe strips
// the first and the last one and runs the truncated path ('F:\DotNet' is not recognized).
// Here the process starts directly, every argument goes through CreateProcess quoting, and
// the SDK still provides the stdio message framing. Clients that spawn the executable
// directly (no cmd.exe wrapper) launch the server the same way.
internal sealed class DirectStdioTransport(StdioClientTransportOptions options) : IClientTransport
{
    static readonly Encoding Utf8 = new UTF8Encoding(false);

    public string Name => options.Name ?? "folira-direct-stdio";
    // The started server, so checks can sample its OS memory counters (capabilities no
    // longer reports process diagnostics).
    public int? ProcessId { get; private set; }

    public async Task<ITransport> ConnectAsync(CancellationToken cancellationToken = default)
    {
        var start = new ProcessStartInfo(options.Command)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardInputEncoding = Utf8,
            StandardOutputEncoding = Utf8,
            StandardErrorEncoding = Utf8,
            WorkingDirectory = options.WorkingDirectory ?? Environment.CurrentDirectory,
        };
        foreach (string argument in options.Arguments ?? [])
            start.ArgumentList.Add(argument);
        if (!options.InheritEnvironmentVariables)
            start.Environment.Clear();
        foreach (var (name, value) in options.EnvironmentVariables ?? new Dictionary<string, string?>())
            start.Environment[name] = value;

        var process = Process.Start(start) ?? throw new IOException("Failed to start MCP server process.");
        ProcessId = process.Id;
        try
        {
            // Drain stderr continuously so a chatty server never blocks on a full pipe.
            process.ErrorDataReceived += (_, e) => { if (e.Data is not null) options.StandardErrorLines?.Invoke(e.Data); };
            process.BeginErrorReadLine();
            var streams = new StreamClientTransport(process.StandardInput.BaseStream, process.StandardOutput.BaseStream);
            return new Session(await streams.ConnectAsync(cancellationToken), process, options.ShutdownTimeout);
        }
        catch
        {
            await StopAsync(process, TimeSpan.Zero);
            throw;
        }
    }

    // Mirrors the SDK's stdio shutdown: close stdin, wait up to the shutdown timeout for a
    // graceful exit, and only then terminate the process tree this transport started.
    static async Task StopAsync(Process process, TimeSpan timeout)
    {
        try { process.StandardInput.Close(); }
        catch (Exception e) when (e is IOException or ObjectDisposedException) { }
        using var wait = new CancellationTokenSource(timeout);
        try { await process.WaitForExitAsync(wait.Token); }
        catch (OperationCanceledException)
        {
            try { process.Kill(entireProcessTree: true); }
            catch (InvalidOperationException) { } // exited in the meantime
            await process.WaitForExitAsync();
        }
        process.Dispose();
    }

    sealed class Session(ITransport inner, Process process, TimeSpan shutdownTimeout) : ITransport
    {
        int disposed;

        public string? SessionId => inner.SessionId;
        public ChannelReader<JsonRpcMessage> MessageReader => inner.MessageReader;

        public Task SendMessageAsync(JsonRpcMessage message, CancellationToken cancellationToken = default)
            => inner.SendMessageAsync(message, cancellationToken);

        public async ValueTask DisposeAsync()
        {
            if (Interlocked.Exchange(ref disposed, 1) != 0)
                return;
            // Stop the process first: its stdout then reaches end of stream and the SDK
            // read loop finishes instead of waiting on an open pipe.
            await StopAsync(process, shutdownTimeout);
            await inner.DisposeAsync();
        }
    }
}
