namespace Folira;

// Server instructions sent once at initialization (ServerOptions.ServerInstructions). They
// hold the few facts an agent needs to interpret every response; field-by-field semantics,
// limits and edge cases are in docs/TOOLS.md and the capabilities tool. Most important
// first, at most 2,000 characters (checked by selftest). Sections of disabled tool sets are
// left out, so the instructions never name a tool the server does not offer.
public static class ServerGuide
{
    public const int MaxLength = 2000;

    public static string Instructions { get; } = For(Toolsets.All);

    public static string For(IReadOnlyCollection<string> toolsets)
    {
        bool read = toolsets.Contains(Toolsets.Read), write = toolsets.Contains(Toolsets.Write),
            native = toolsets.Contains(Toolsets.Native), render = toolsets.Contains(Toolsets.Render);
        var text = new System.Text.StringBuilder();
        text.Append("Folira ").Append(write ? "reads and edits" : "works with")
            .Append(" local Excel workbooks (.xlsx spreadsheets").Append(read ? "; read only: .xlsm, .xls, .xlsb, and .csv/.tsv as one text sheet csv" : "")
            .Append(") and Word documents (.docx").Append(read ? "; read only: .docm, .doc" : "").Append(").");
        if (read) text.Append(" Reads never change the file; Office converts a copy of binary .xls/.xlsb/.doc; HTML named .xls/.doc/.htm is a document; its tables are also sheets table1, ...");
        string? office = (render, native) switch
        {
            (true, true) => "Rendering, PDF export and native Excel tools",
            (true, false) => "Rendering and PDF export",
            (false, true) => "Native Excel tools",
            _ => null,
        };
        if (office is not null) text.Append(' ').Append(office).Append(" use a Folira-owned Office.");
        text.Append('\n');
        if (read)
            text.Append("Flow: inspect (sheets or headings) -> find_rows (rows by key) or search "
                + "(any text) -> read (ranges or Word blocks; part: comments, headers, footers, notes). compare diffs "
                + "ranges or documents.\n");
        if (read || native)
            text.Append("Paging: while pagination.hasMore, repeat with continuation=pagination.next and the same "
                + "arguments.\n");
        text.Append("source.revision (the file's SHA256) is expectedRevision for follow-up reads and every edit; "
            + "a changed file is refused. Locators hold within one revision.\n");
        if (read || write || native || render)
            text.Append("Above the size limit Folira asks the user; if declined (source_limit), do not retry.\n");
        if (read || native)
            text.Append("Values are as last saved; reads never recalculate: formula results can be stale.");
        if (native)
            text.Append(" Native reads show calculation:\"stored\"; after recalculate_workbook, \"fresh\".");
        if (read || native) text.Append('\n');
        if (read)
        {
            text.Append("Workbook table format (default): typed values (null = blank, numbers, booleans, text, {\"error\":code}, {\"image\":name}); "
                + "dates/times as ISO text, not serials. notes[column]: formulas, and stored ValueType/Value where a value differs. "
                + "In read, formats[k] indexes metadata.table.formats; unsupported_number_format: stored number, maybe a date serial. "
                + "metadata.table.columns[selection][k] is values[k]'s column letter. format compact gives every cell field.\n");
            // Word read format table (lean): docs/TOOLS.md has the full cell shape and locator rule.
            text.Append("Word tables (read): rows of cell text (object if merged or not one plain paragraph); "
                + "cell locator = table locator/row/r/cell/c, r from firstRow if split.\n");
        }
        if (write)
            text.Append("Edits: write to a new outputPath (create_working_copy copies a file) with expectedRevision; overwriting "
                + "the source needs overwrite=true, keeps a checkpoint (list_checkpoints, restore_checkpoint). "
                + "External links are not refreshed.\n");
        if (toolsets.Contains(Toolsets.Support))
            text.Append("Use report_issue for a Folira bug or confusing result.");
        return text.ToString().TrimEnd('\n');
    }
}
