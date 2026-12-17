using System.Text.Json;
using System.Text.Json.Nodes;

namespace Folira;

// Projection only: native activation, snapshots and ownership stay in NativeExcel.
internal static class NativeReadOutput
{
    public static void Validate(string format, int pageSize, int maxPageBytes)
    {
        if (format is not ("compact" or "detailed") || pageSize is < PageLimits.MinPageSize or > PageLimits.MaxPageSize || maxPageBytes is < PageLimits.MinPageBytes or > PageLimits.MaxPageBytes)
            throw new InputException("format must be compact or detailed, pageSize 1..200 and maxPageBytes 1024..220000.");
    }
    public static object Query(string path, string sheet, string range, bool appearance, string format, bool skipBlanks, string? observationId = null, bool numberFormatHints = false)
        => new { path = Path.GetFullPath(path).ToUpperInvariant(), operation = "native-range", sheet, range, appearance, format, skipBlanks, observationId, numberFormatHints };
    public static JsonObject Project(object response, ReadPagination pagination, string path, string sheet, string range,
        bool appearance, string format, bool skipBlanks, int pageSize, int maxPageBytes, string? continuation, CancellationToken ct, string? observationId = null, bool numberFormatHints = false)
    {
        Validate(format, pageSize, maxPageBytes);
        var data = JsonSerializer.SerializeToNode(response)!.AsObject();
        var native = data["native"]!.AsObject();
        var columns = new JsonObject(); var rows = new JsonObject();
        var items = new List<object>();
        foreach (var value in native["items"]!.AsArray())
        {
            ct.ThrowIfCancellationRequested();
            var item = value!.DeepClone().AsObject();
            if (skipBlanks && item["nativeValueType"]?.GetValue<string>() == "blank" && item["formula"] is null) continue;
            // The per-item semantics and colour-encoding texts are the same for every cell; the
            // response says calculation once and docs/TOOLS.md explains the fields.
            item.Remove("semantics");
            if (item["display"] is JsonObject shown) shown.Remove("colorEncoding");
            if (format == "compact")
            {
                item.Remove("sheet");
                if (item["display"] is JsonObject display)
                {
                    string address = item["address"]!.GetValue<string>();
                    string column = new(address.TakeWhile(char.IsLetter).ToArray()); string row = address[column.Length..];
                    if (display["columnWidth"] is JsonNode width) columns[column] = width.DeepClone();
                    else display["columnWidthUnavailable"] = true;
                    if (display["rowHeight"] is JsonNode height) rows[row] = height.DeepClone();
                    else display["rowHeightUnavailable"] = true;
                    display.Remove("columnWidth"); display.Remove("rowHeight");
                    if (display["numberFormat"] is null) display["numberFormatUnavailable"] = true;
                    else if (display["numberFormat"]?.GetValue<string>() == "General") display.Remove("numberFormat");
                    if (display["merged"]?.GetValue<bool>() == false) display.Remove("mergeArea");
                }
                RemoveNulls(item);
            }
            items.Add(item);
        }
        string revision = data["source"]!["revision"]!.GetValue<string>();
        var page = JsonSerializer.SerializeToNode(pagination.Page(items, Query(path, sheet, range, appearance, format, skipBlanks, observationId, numberFormatHints), revision, pageSize, continuation, ct, maxPageBytes))!;
        if (observationId is not null)
        {
            if (page["pagination"]!["next"] is JsonNode next)
                page["pagination"]!["next"] = observationId + "." + next.GetValue<string>();
            native["observation"] = JsonSerializer.SerializeToNode(new { id = observationId, reused = continuation is not null });
        }
        native["items"] = page["items"]!.DeepClone(); native["pagination"] = page["pagination"]!.DeepClone();
        native.Remove("calculation");
        // Widths and heights shared by the compact cells of this range; per-cell Unavailable
        // flags override them.
        if (columns.Count > 0) native["columnWidths"] = columns;
        if (rows.Count > 0) native["rowHeights"] = rows;
        return data;
    }
    static void RemoveNulls(JsonObject value)
    {
        foreach (var key in value.Select(p => p.Key).ToArray())
            if (value[key] is null) value.Remove(key);
            else if (value[key] is JsonObject child) RemoveNulls(child);
    }
}
