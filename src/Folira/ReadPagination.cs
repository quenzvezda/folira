using System.Security.Cryptography;
using System.Text.Json;

namespace Folira;

public sealed class ReadPagination
{
    readonly byte[] secret = RandomNumberGenerator.GetBytes(32);
    // Items: for a converted legacy file, the SHA256 of every item returned so far. A later
    // page re-reads the snapshot (possibly converted again after the cache expired) and
    // continues only if the items before its offset are byte-identical, so pages never mix
    // two conversions.
    sealed record Cursor(string Query, string Revision, int Offset, [property: System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)] string? Items = null);
    static FoliraException ConversionChanged() => new("conversion_changed", "The file was converted again by Office since the previous page and the earlier pages no longer match; pages cannot mix conversions.", "Restart the query without continuation.");
    static FoliraException BadCursor() => new("invalid_cursor", "Continuation token is invalid or belongs to another query/server.", "Use the unchanged query and a token returned by this server; begin again after server restart.");
    static string Digest(object query) => Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(query)));
    public int Validate(object query, string revision, int pageSize, string? continuation, int maxPageBytes = 220000, int? softPageBytes = null)
        => Check(query, revision, pageSize, continuation, maxPageBytes, softPageBytes).Offset;
    (int Offset, string? Items) Check(object query, string revision, int pageSize, string? continuation, int maxPageBytes, int? softPageBytes)
    {
        if (pageSize is < PageLimits.MinPageSize or > PageLimits.MaxPageSize)
            throw new InputException("pageSize must be 1..200.");
        if (maxPageBytes is < PageLimits.MinPageBytes or > PageLimits.MaxPageBytes || softPageBytes is < PageLimits.MinPageBytes or > PageLimits.MaxPageBytes)
            throw new InputException("maxPageBytes must be 1024..220000.");
        string digest = Digest(new { query, pageSize, maxPageBytes, softPageBytes });
        int offset = 0;
        string? itemsDigest = null;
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
                itemsDigest = cursor.Items;
            }
            catch (Exception e) when (e is FormatException or JsonException) { throw BadCursor(); }
        }
        return (offset, itemsDigest);
    }
    // maxPageBytes is a hard bound on the items array. softPageBytes, when set, ends the page
    // before an item that would cross it, except the first item of a page, which may use up to
    // maxPageBytes: a page stays small without making a large table or paragraph unreadable.
    // bindItems: the items come from a converted snapshot (see Cursor.Items).
    public Dictionary<string, object?> Page(IEnumerable<object> sequence, object query, string revision, int pageSize, string? continuation, CancellationToken ct, int maxPageBytes = 220000, object? metadata = null, int? softPageBytes = null, bool bindItems = false)
    {
        var (offset, expectedItems) = Check(query, revision, pageSize, continuation, maxPageBytes, softPageBytes);
        if (continuation is not null && bindItems != (expectedItems is not null)) throw BadCursor();
        string digest = Digest(new { query, pageSize, maxPageBytes, softPageBytes });
        var items = new List<object>();
        int index = 0, bytes = 2; // JSON array brackets, plus commas below
        bool more = false, prefixChecked = offset == 0;
        using var itemsHash = bindItems ? IncrementalHash.CreateHash(HashAlgorithmName.SHA256) : null;
        void CheckPrefix()
        {
            prefixChecked = true;
            if (offset > 0 && !CryptographicOperations.FixedTimeEquals(Convert.FromBase64String(expectedItems!), itemsHash!.GetCurrentHash())) throw ConversionChanged();
        }
        foreach (var item in sequence)
        {
            ct.ThrowIfCancellationRequested();
            if (index++ < offset)
            {
                itemsHash?.AppendData(JsonSerializer.SerializeToUtf8Bytes(item, Contract.OutputJson));
                continue;
            }
            if (itemsHash is not null && !prefixChecked) CheckPrefix();
            if (items.Count == pageSize)
            {
                more = true;
                break;
            }
            byte[] serialized = JsonSerializer.SerializeToUtf8Bytes(item, Contract.OutputJson);
            int size = serialized.Length;
            int addedBytes = size + (items.Count == 0 ? 0 : 1);
            if (bytes + addedBytes > maxPageBytes || items.Count > 0 && bytes + addedBytes > softPageBytes)
            {
                if (items.Count == 0)
                    throw softPageBytes is null
                        ? new FoliraException("item_limit", "One complete structured item exceeds maxPageBytes; it has not been silently truncated.", "Increase maxPageBytes up to 220000, select fewer columns or a smaller block. Restart the query when changing its budget.")
                        : new FoliraException("item_limit", FormattableString.Invariant($"One complete structured item exceeds the {maxPageBytes}-byte page limit; it has not been silently truncated."), "Select a smaller block, fewer columns or a narrower query.");
                more = true;
                break;
            }
            items.Add(item);
            itemsHash?.AppendData(serialized);
            bytes += addedBytes;
        }
        if (itemsHash is not null && !prefixChecked) CheckPrefix();
        string? next = null;
        if (more)
        {
            byte[] body = JsonSerializer.SerializeToUtf8Bytes(new Cursor(digest, revision, offset + items.Count, itemsHash is null ? null : Convert.ToBase64String(itemsHash.GetCurrentHash())));
            next = Convert.ToBase64String(body) + "." + Convert.ToBase64String(HMACSHA256.HashData(secret, body));
        }
        // Only what this page needs: echoes of the request (page size, byte budget) and static
        // explanations live in docs/TOOLS.md and the server instructions.
        var paging = new Dictionary<string, object?> { ["returned"] = items.Count, ["hasMore"] = more };
        if (next is not null) paging["next"] = next;
        if (more) paging["reason"] = items.Count == pageSize ? "item_count_limit" : "page_byte_limit";
        if (offset > 0) paging["offset"] = offset;
        var page = new Dictionary<string, object?> { ["items"] = items, ["pagination"] = paging };
        if (metadata is not null) page["metadata"] = metadata;
        return page;
    }
}
