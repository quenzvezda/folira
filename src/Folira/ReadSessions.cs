using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Folira;

// Reuse is opt-in. The SHA256 belongs to one continuously held M1 SourceLease,
// never to a size/timestamp-only cache. Absolute expiry does not slide on use.
public sealed class ReadSessions : IDisposable
{
    sealed record Entry(SourceLease Lease, DateTime Expires, long Deadline);
    readonly object gate = new();
    readonly Dictionary<string, Entry> entries = [];
    readonly Timer timer;
    readonly FilePolicy policy;
    readonly TimeSpan lifetime;
    bool disposed;
    public ReadSessions(FilePolicy policy, TimeSpan? lifetime = null)
    {
        this.policy = policy;
        this.lifetime = lifetime ?? TimeSpan.FromSeconds(30);
        timer = new Timer(_ => Sweep(), null, TimeSpan.FromMilliseconds(250), TimeSpan.FromMilliseconds(250));
    }
    void Sweep()
    {
        try
        {
            lock (gate) Expire();
        }
        catch
        {
            Console.Error.WriteLine("{\"level\":\"warning\",\"code\":\"session_cleanup_failed\"}");
        }
    }
    void Expire()
    {
        foreach (string id in entries.Where(e => Stopwatch.GetTimestamp() >= e.Value.Deadline).Select(e => e.Key).ToArray())
        {
            entries[id].Lease.Dispose();
            entries.Remove(id);
        }
    }
    public object Open(string path, string? expectedRevision)
    {
        lock (gate)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            Expire();
            if (entries.Count >= 2)
                throw new FoliraException("session_limit", "Two read sessions are already open.", "Close a session or wait for its absolute 30-second expiry.");
            var lease = policy.OpenSource(path, expectedRevision);
            string id = Guid.NewGuid().ToString("N");
            var expires = DateTime.UtcNow + lifetime;
            entries.Add(id, new(lease, expires, Stopwatch.GetTimestamp() + (long)(lifetime.TotalSeconds * Stopwatch.Frequency)));
            return new
            {
                sessionId = id,
                source = new
                {
                    path = lease.Path,
                    revision = lease.Revision
                },
                expiresUtc = expires,
                readLockHeld = true,
                revisionValidation = "SHA256 computed once; reuse only while original source handle and ancestor guards remain held; normal writes/replacement blocked"
            };
        }
    }
    public bool Close(string id)
    {
        lock (gate)
        {
            if (!entries.Remove(id, out var entry))
                return false;
            entry.Lease.Dispose();
            return true;
        }
    }
    public T Use<T>(string path, string? expectedRevision, string? sessionId, CancellationToken ct, Func<SourceLease, DateTime?, T> action)
    {
        path = policy.Authorize(path);
        if (ct.IsCancellationRequested)
        {
            if (sessionId is not null)
                Close(sessionId);
            ct.ThrowIfCancellationRequested();
        }
        if (sessionId is null)
        {
            using var lease = policy.OpenSource(path, expectedRevision);
            T result = action(lease, null);
            lease.Verify();
            ct.ThrowIfCancellationRequested();
            return result;
        }
        lock (gate)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            Expire();
            if (!entries.TryGetValue(sessionId, out var entry))
                throw new FoliraException("session_expired", "Read session is closed, expired, or belongs to another server.", "Open a new read session or perform a stateless read with the expected revision.");
            if (!path.Equals(entry.Lease.Path, StringComparison.OrdinalIgnoreCase))
                throw new FoliraException("session_mismatch", "Session belongs to a different source path.", "Use the source path returned by open_read_session.");
            if (expectedRevision is not null && expectedRevision != entry.Lease.Revision)
                throw new FoliraException("stale_revision", "The requested revision does not match this held source.", "Use the session revision or close the session and inspect the saved file again.");
            try
            {
                entry.Lease.ValidateHeldHandle();
                T result = action(entry.Lease, entry.Expires);
                entry.Lease.ValidateHeldHandle();
                ct.ThrowIfCancellationRequested();
                return result;
            }
            catch (OperationCanceledException)
            {
                Close(sessionId);
                throw;
            }
            finally
            {
                Expire();
            }
        }
    }
    public void Dispose()
    {
        lock (gate)
        {
            if (disposed)
                return;
            disposed = true;
            timer.Dispose();
            foreach (var entry in entries.Values)
                entry.Lease.Dispose();
            entries.Clear();
        }
    }
}

public sealed class ReadPagination
{
    readonly byte[] secret = RandomNumberGenerator.GetBytes(32);
    sealed record Cursor(string Query, string Revision, int Offset);
    static FoliraException BadCursor() => new("invalid_cursor", "Continuation token is invalid or belongs to another query/server.", "Use the unchanged query and a token returned by this server; begin again after server restart.");
    static string Digest(object query) => Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(query)));
    public object Page(IEnumerable<object> sequence, object query, string revision, int pageSize, string? continuation, string[] limitations, CancellationToken ct)
    {
        if (pageSize is < 1 or > 200)
            throw new ArgumentException("pageSize 1..200");
        string digest = Digest(query);
        int offset = 0;
        if (continuation is not null)
        {
            if (continuation.Length > 4096)
                throw BadCursor();
            try
            {
                string[] parts = continuation.Split('.');
                if (parts.Length != 2)
                    throw BadCursor();
                byte[] body = Convert.FromBase64String(parts[0]), tag = Convert.FromBase64String(parts[1]);
                if (!CryptographicOperations.FixedTimeEquals(tag, HMACSHA256.HashData(secret, body)))
                    throw BadCursor();
                var cursor = JsonSerializer.Deserialize<Cursor>(body) ?? throw BadCursor();
                if (cursor.Query != digest || cursor.Offset < 0 || cursor.Offset > 20000000)
                    throw BadCursor();
                if (cursor.Revision != revision)
                    throw new FoliraException("stale_revision", "The document changed since the previous page.", "Restart the query with the current revision; pages cannot mix revisions.");
                offset = cursor.Offset;
            }
            catch (Exception e) when (e is FormatException or JsonException) { throw BadCursor(); }
        }
        var items = new List<object>();
        int index = 0, bytes = 0;
        bool more = false;
        foreach (var item in sequence)
        {
            ct.ThrowIfCancellationRequested();
            if (index++ < offset)
                continue;
            int size = JsonSerializer.SerializeToUtf8Bytes(item).Length;
            if (size > 220000)
                throw new FoliraException("item_limit", "One structured item exceeds the 220 KB page budget; it has not been silently truncated.", "Select fewer columns or a smaller supported Word block.");
            if (items.Count == pageSize || bytes + size > 220000)
            {
                more = true;
                break;
            }
            items.Add(item);
            bytes += size;
        }
        string? next = null;
        if (more)
        {
            byte[] body = JsonSerializer.SerializeToUtf8Bytes(new Cursor(digest, revision, offset + items.Count));
            next = Convert.ToBase64String(body) + "." + Convert.ToBase64String(HMACSHA256.HashData(secret, body));
        }
        return new
        {
            items,
            pagination = new
            {
                offset,
                returned = items.Count,
                hasMore = more,
                truncated = more,
                next,
                pageSize,
                itemJsonBytes = bytes,
                reason = more ? items.Count == pageSize ? "item_count_limit" : "page_byte_limit" : null,
                scope = "continuation stays within the original selection; not the entire document"
            },
            limitations
        };
    }
}
