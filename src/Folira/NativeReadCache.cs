namespace Folira;

internal sealed class NativeReadCache(TimeProvider? timeProvider = null)
{
    internal const int Capacity = 4;
    internal const int LifetimeSeconds = 120;
    const int MaxEntryBytes = NativeReadLimits.MaxWorkerLineBytes + 8192;
    readonly TimeProvider clock = timeProvider ?? TimeProvider.System;
    readonly object gate = new();
    readonly Dictionary<string, Entry> entries = new(StringComparer.Ordinal);
    sealed record Entry(byte[] Data, long StoredAt);

    internal void Store(string id, byte[] data)
    {
        if (data.Length > MaxEntryBytes)
            throw new FoliraException("output_limit", "The native observation exceeds the continuation cache limit.", "Read a smaller range.");
        lock (gate)
        {
            long now = clock.GetTimestamp();
            Sweep(now);
            if (entries.Count >= Capacity)
                entries.Remove(entries.MinBy(pair => pair.Value.StoredAt).Key);
            entries.Add(id, new(data, now));
        }
    }

    internal byte[] Get(string id)
    {
        lock (gate)
        {
            Sweep(clock.GetTimestamp());
            if (entries.TryGetValue(id, out var entry)) return entry.Data;
        }
        throw new FoliraException("continuation_expired", "The native observation expired or was evicted.", "Start the range query again without continuation.");
    }

    void Sweep(long now)
    {
        foreach (string id in entries.Where(pair => clock.GetElapsedTime(pair.Value.StoredAt, now) >= TimeSpan.FromSeconds(LifetimeSeconds)).Select(pair => pair.Key).ToArray())
            entries.Remove(id);
    }
}
