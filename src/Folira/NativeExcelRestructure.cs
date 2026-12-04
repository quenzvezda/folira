using System.Diagnostics;
using System.Text.Json;

namespace Folira;

// Coordinator side of restructure_workbook. It shares the serialized native lane,
// the persistent owned worker, its 90-second request bound and ownership-safe recovery
// with read_native_range/recalculate_workbook. Publication stays in DocumentWrites.
public sealed partial class NativeExcel
{
    // The worker refuses command lines above 16000 characters.
    const int MaxRestructureCommandChars = 15_000;

    internal async Task<JsonElement> RestructureAsync(string input, string output, IReadOnlyList<RestructureOperation> operations, CancellationToken ct)
    {
        if (!await Office.Lane.WaitAsync(0, ct)) throw Error("native_busy", "Another native operation is running.");
        try
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            // All content refusals and operation checks happen before Office activation.
            int saveCalculation = WorkbookRestructure.Preflight(input, operations);
            ct.ThrowIfCancellationRequested();
            var artifacts = new ArtifactLease(policy, Path.GetDirectoryName(output));
            bool retain = false;
            try
            {
                NativeProgress.Report("Staging a disposable workbook copy");
                string working = Path.Combine(artifacts.DirectoryPath, "working-" + artifacts.Id + ".xlsx");
                using (var from = File.OpenRead(input))
                using (var copy = new FileStream(working, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    await from.CopyToAsync(copy, ct);
                    await copy.FlushAsync(ct);
                }
                var command = new { operation = "restructure", path = working, operations, saveCalculation };
                if (JsonSerializer.Serialize(command).Length > MaxRestructureCommandChars)
                    throw new FoliraException("invalid_operation", "The operation list exceeds the native command size bound.", "Send fewer or shorter operations per call.");

                async Task<JsonElement> Operation()
                {
                    await StartAsync();
                    // Keep at most two workbooks open in the worker: one cached snapshot
                    // plus the restructure copy (the empty controller is separate).
                    while (snapshots.Count >= 2)
                    {
                        var old = snapshots[0];
                        await SendAsync(new { operation = "evict", path = old.Path });
                        snapshots.RemoveAt(0);
                        old.Artifacts.Dispose();
                    }
                    NativeProgress.Report("Excel is applying the operations");
                    return await SendAsync(command);
                }

                // Keep leases until actual recovery: do not abandon the in-flight Task on timeout.
                Task<JsonElement> task = Operation();
                JsonElement result;
                try { result = await task.WaitAsync(timeout, ct); }
                catch (Exception e)
                {
                    bool recovered = await RecoverAsync();
                    try { await task; } catch { }
                    Capabilities.Record("excel", false);
                    if (!recovered)
                    {
                        // Excel may still hold the copy: retain the directory guard.
                        retain = true;
                        lock (uncertain) uncertain.Add(artifacts);
                    }
                    string code = e is TimeoutException ? "native_timeout" : e is OperationCanceledException ? "native_cancelled" : e is FoliraException f ? f.Code : "native_failed";
                    throw Error(code, (e is FoliraException ? e.Message + " " : "Native request failed. ")
                        + "Recovery " + (recovered ? "confirmed owned process exit." : "could not confirm cleanup; native cache quarantined.")
                        + " The restructured copy was not published.");
                }
                Capabilities.Record("excel", true);
                if (result.TryGetProperty("refusal", out var refusal))
                    throw Refusal(refusal);
                ct.ThrowIfCancellationRequested();
                // The worker saved and closed the copy; verify it before handing it on.
                using (var verified = new SourceLease(working, null, policy.MaxSourceBytes))
                using (var package = ReadingPackage.Open(working))
                    _ = ReadingPackage.Load(package, "xl/workbook.xml");
                File.Move(working, output, false);
                return result;
            }
            finally
            {
                if (!retain) artifacts.Dispose();
            }
        }
        finally
        {
            lastUse = Stopwatch.GetTimestamp();
            Office.Lane.Release();
        }
    }

    static FoliraException Refusal(JsonElement refusal)
    {
        int index = refusal.GetProperty("operationIndex").GetInt32();
        string type = refusal.GetProperty("type").GetString()!;
        string reason = refusal.GetProperty("code").GetString() switch
        {
            "merge_would_discard" => "merging would discard values outside the top-left cell",
            _ => "Excel refused it (for example a table, array formula, PivotTable or data at the worksheet edge blocks it)"
        };
        return new FoliraException("restructure_refused",
            $"Operation {index} ({type}) was refused: {reason}. The copy was discarded unsaved; nothing was published.",
            "Inspect the workbook, change or remove that operation, and retry with the same expectedRevision.");
    }
}
