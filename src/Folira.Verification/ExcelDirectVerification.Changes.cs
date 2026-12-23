using System.Text.Json;
using static Folira.ReadingPackage;

namespace Folira;

// compare mode=rows, workbook_changes and the history behind it: its switch, limits and cleanup.
public static partial class ExcelDirectVerification
{
    const string ChangeStyles = "<fills count='4'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill><fill><patternFill patternType='solid'><fgColor rgb='FFFFFF00'/></patternFill></fill><fill><patternFill patternType='solid'><fgColor rgb='FFFFFFFF'/></patternFill></fill></fills>"
        + "<cellXfs count='4'><xf numFmtId='0' fillId='0'/><xf numFmtId='14' fillId='0'/><xf numFmtId='0' fillId='2'/><xf numFmtId='0' fillId='3'/></cellXfs>";

    // A row of a change fixture: "~" marks a yellow cell, "#" a number, "@" a date serial, "" no cell.
    static string ChangeRow(int row, bool hidden, params string[] values) => $"<row r='{row}'{(hidden ? " hidden='1'" : "")}>" + string.Concat(values.Select((v, i) =>
    {
        string address = Column(i + 1) + row;
        int style = v.StartsWith('~') ? 2 : v.StartsWith('@') ? 1 : 0;
        if (style == 2) v = v[1..];
        return v.Length == 0 && style == 0 ? "" : v.Length == 0 ? $"<c r='{address}' s='{style}'/>"
            : v[0] is '#' or '@' ? $"<c r='{address}' s='{style}'><v>{v[1..]}</v></c>"
            : $"<c r='{address}' s='{style}' t='inlineStr'><is><t xml:space='preserve'>{System.Security.SecurityElement.Escape(v)}</t></is></c>";
    })) + "</row>";

    static string ChangeBook(string path, params (string Name, string Rows, string State)[] sheets)
    {
        File.Delete(path);
        Package(path, sheets.Select(s => new SheetPart(s.Name, Sheet(s.Rows), null, s.State)).ToArray(), "", new() { ["xl/styles.xml"] = ($"<styleSheet xmlns='{S}'>{ChangeStyles}</styleSheet>", null) },
            $"<Relationship Id='st' Type='{R}/styles' Target='styles.xml'/>");
        return path;
    }

    static object ChangeChecks(string directory, Tools tools)
    {
        string[] header = ["No", "Status", "Title", "Date", "Note"];
        const string longText = "The audit team cannot upload the sampling file for the credit working paper because the page shows a validation message after saving";
        static string Rows(params string[] rows) => string.Concat(rows);
        string old = ChangeBook(Path.Combine(directory, "changes-old.xlsx"),
            ("Defects", Rows(ChangeRow(1, false, "Open", "#4"), ChangeRow(3, false, header),
                ChangeRow(4, false, "", "Open", "Login page fails for new users", "@46000", "seen by Ani"),
                ChangeRow(5, false, "", "Open", longText, "@46001", "seen by Budi"),
                ChangeRow(6, false, "", "Open", "Report total is wrong in March", "@46002", "seen by Citra"),
                ChangeRow(7, false, "", "Open", "Export button does nothing at all", "@46003", " "),
                ChangeRow(8, false, "", "Closed", "Colour of the header is too dark", "@46004", "minor")), "visible"),
            ("Same", Rows(ChangeRow(1, false, "A", "B"), ChangeRow(2, false, "#1.0", "x")), "visible"),
            ("Gone", ChangeRow(1, false, "A", "B"), "visible"), ("State", ChangeRow(1, false, "A", "B"), "visible"));
        // The rows moved; one is new, one gone; a note column is gone and an owner column new.
        string[] newHeader = ["No", "Status", "Title", "Date", "Owner"];
        string now = ChangeBook(Path.Combine(directory, "changes-new.xlsx"),
            ("Defects", Rows(ChangeRow(2, false, "Open", "#2"), ChangeRow(4, false, newHeader),
                ChangeRow(5, false, "", "~Open", "~Report total is wrong in March", "@46002"),
                ChangeRow(6, true, "", "Closed", longText + " twice", "@46001", "Dewi"),
                ChangeRow(7, false, "", "Open", "Printing cuts off the last column", "@46010"),
                ChangeRow(8, false, "", "Open", "Login page fails for new users", "@46000"),
                ChangeRow(9, false, "", "Open", "Export button does nothing at all", "@46003")), "visible"),
            ("Same", Rows(ChangeRow(1, false, "A", "B"), ChangeRow(2, false, "#1", "x"), ChangeRow(3, false, "", " ")), "visible"),
            ("Added", ChangeRow(1, false, "A", "B"), "visible"), ("State", ChangeRow(1, false, "A", "B"), "hidden"));

        JsonElement[] Compare(string left, string right, string[]? sheets = null, string? keyHeader = null, int? headerRow = null)
            => Items(tools.Compare(left, right, mode: "rows", sheets: sheets, keyHeader: keyHeader, headerRow: headerRow).Result).EnumerateArray().ToArray();
        JsonElement Summary(JsonElement[] items, string sheet) => items.Single(i => i.TryGetProperty("summary", out _) && i.GetProperty("sheet").GetString() == sheet);
        static JsonElement Change(JsonElement[] items, string change, int row) => items.Single(i => i.TryGetProperty("change", out var c) && c.GetString() == change && i.GetProperty(change == "removed" ? "oldRow" : "row").GetInt32() == row);
        var all = Compare(old, now);
        var defects = Summary(all, "Defects");
        Check(defects.GetProperty("rows").GetRawText() == "{\"old\":5,\"new\":5,\"unchanged\":2,\"changed\":2,\"added\":1,\"removed\":1}" && defects.GetProperty("headerRow").GetRawText() == "{\"old\":3,\"new\":4}"
            && defects.GetProperty("matchedBy").GetString() == "contents" && defects.GetProperty("columnsAdded")[0].GetString() == "Owner" && defects.GetProperty("columnsRemoved")[0].GetString() == "Note" && defects.GetProperty("nowHidden").GetInt32() == 1,
            "rows without a key are matched by contents wherever they moved: " + defects.GetRawText());
        var edited = Change(all, "changed", 6);
        Check(edited.GetProperty("oldRow").GetInt32() == 5 && edited.GetProperty("cells").GetProperty("Status").GetRawText() == "{\"old\":\"Open\",\"new\":\"Closed\"}" && edited.GetProperty("cells").TryGetProperty("Title", out _)
            && edited.GetProperty("hidden").GetRawText() == "{\"old\":false,\"new\":true}" && edited.GetProperty("context").GetProperty("Date").GetString()!.StartsWith("2025-12-", StringComparison.Ordinal), "a changed row lists old and new values, its hidden state and unchanged values that identify it: " + edited.GetRawText());
        Check(Change(all, "changed", 5).GetProperty("fills").GetRawText() == "{\"B:C\":{\"old\":null,\"new\":\"FFFF00\"}}" && !Change(all, "changed", 5).TryGetProperty("cells", out _), "a new fill alone is a change");
        Check(Change(all, "added", 7).GetProperty("values").GetProperty("Title").GetString() == "Printing cuts off the last column" && Change(all, "removed", 8).GetProperty("values").GetProperty("Note").GetString() == "minor", "new and removed rows are listed whole");
        Check(all.Single(i => i.TryGetProperty("change", out var c) && c.GetString() == "aboveHeader").GetProperty("cells").GetRawText() == "{\"B2\":{\"old\":4,\"new\":2}}", "cells above the header are compared from the header up");
        Check(Summary(all, "Same").GetProperty("status").GetString() == "unchanged" && Summary(all, "Added").GetProperty("status").GetString() == "added" && Summary(all, "Gone").GetProperty("status").GetString() == "removed"
            && Summary(all, "State").GetProperty("state").GetRawText() == "{\"old\":\"visible\",\"new\":\"hidden\"}", "equal numbers and blank text are no change; added, removed and hidden sheets are reported");
        Check(Compare(old, now, ["Same"]).Length == 1 && Compare(old, old).All(i => i.GetProperty("status").GetString() == "unchanged"), "sheets limits the comparison; a file equals itself");

        // Keys: rows that share nothing else, a repeated key, and rows that resemble two others.
        string keyed(string name, params string[] rows) => ChangeBook(Path.Combine(directory, name), ("K", ChangeRow(1, false, "Key", "Value", "Text") + Rows(rows), "visible"));
        string k1 = keyed("keys-old.xlsx", ChangeRow(2, false, "A-1", "one", "first"), ChangeRow(3, false, "A-2", "two", "second"), ChangeRow(4, false, "A-3", "same", "third"), ChangeRow(5, false, "A-3", "other", "fourth"));
        string k2 = keyed("keys-new.xlsx", ChangeRow(2, false, "A-3", "other", "fourth!"), ChangeRow(3, false, "A-3", "same", "third"), ChangeRow(4, false, "A-2 ", "2", "zwei"), ChangeRow(5, false, "A-4", "one", "first"));
        var byKey = Compare(k1, k2, keyHeader: "Key");
        Check(Summary(byKey, "K").GetProperty("rows").GetRawText() == "{\"old\":4,\"new\":4,\"unchanged\":1,\"changed\":2,\"added\":1,\"removed\":1}" && Summary(byKey, "K").GetProperty("matchedBy").GetString() == "key"
            && Change(byKey, "changed", 4).GetProperty("oldRow").GetInt32() == 3 && Change(byKey, "removed", 2).GetProperty("values").GetProperty("Key").GetString() == "A-1", "keyHeader pairs rows by key, and rows of a repeated key by contents: " + Summary(byKey, "K").GetRawText());
        string twin1 = keyed("twins-old.xlsx", ChangeRow(2, false, "", "a", "the same long description of a defect"), ChangeRow(3, false, "", "b", "something else entirely here"));
        string twin2 = keyed("twins-new.xlsx", ChangeRow(2, false, "", "c", "the same long description of a defect"), ChangeRow(3, false, "", "d", "the same long description of a defect"));
        Check(Compare(twin1, twin2).Count(i => i.TryGetProperty("uncertain", out var u) && u.ValueKind == JsonValueKind.True) == 1, "a row that two others resemble equally is marked uncertain");
        string clip1 = keyed("clip-old.xlsx", ChangeRow(2, false, "L", "v", new string('a', 900) + "X" + new string('b', 900))), clip2 = keyed("clip-new.xlsx", ChangeRow(2, false, "L", "v", new string('a', 900) + "Y" + new string('b', 900)));
        var clipped = Change(Compare(clip1, clip2, keyHeader: "Key"), "changed", 2).GetProperty("cells").GetProperty("Text");
        Check(clipped.GetProperty("old").GetString()!.Contains('X') && clipped.GetProperty("new").GetString()!.Contains('Y') && clipped.GetProperty("clipped").GetRawText() == "{\"from\":800,\"oldLength\":1801,\"newLength\":1801}", "long texts are cut around their first difference, and say so");

        Error(tools.Compare(old, now, mode: "rows", keyHeader: "Missing").Result, "invalid_input", "an unknown key header is refused");
        Error(tools.Compare(old, now, new("Defects", "A1"), mode: "rows").Result, "invalid_input", "ranges are refused with mode=rows");
        Error(tools.Compare(old, now, new("Defects", "A1"), new("Defects", "A1"), sheets: ["Defects"]).Result, "invalid_input", "sheets are refused without mode=rows");
        Error(tools.Compare(old, now, mode: "rows", sheets: ["Nope"]).Result, "sheet_not_found", "an unknown sheet is refused");
        string csvOld = Path.Combine(directory, "rows-old.csv"), csvNew = Path.Combine(directory, "rows-new.csv");
        File.WriteAllText(csvOld, "Key,Status\nD-1,Open\nD-2,Open\n");
        File.WriteAllText(csvNew, "Key,Status\nD-2,Closed\nD-1,Open\n");
        Check(Change(Compare(csvOld, csvNew, keyHeader: "Key"), "changed", 2).GetProperty("cells").GetProperty("Status").GetProperty("new").GetString() == "Closed", "CSV files compare by rows");

        HistoryChecks(directory, old, now);
        return new { rows = all.Length };
    }

    static void HistoryChecks(string directory, string old, string now)
    {
        string store = Path.Combine(directory, "history"), file = Path.Combine(directory, "tracked.xlsx");
        var time = new DateTime(2026, 12, 1, 3, 0, 0, DateTimeKind.Utc);
        var history = new WorkbookHistory(store, new HistoryLimits(VersionsPerFile: 3), () => time);
        using var tools = new Tools(new FilePolicy([directory])) { History = history };
        CallToolChanges(tools, file, old, out var off);
        Check(ErrorField(off, "code") == "history_off" && ErrorField(off, "action")!.Contains("history on", StringComparison.Ordinal) && !Directory.Exists(store), "history is off by default, stores nothing and says how the user turns it on");
        history.TurnOn();
        string oldRevision = Revision(old), newRevision = Revision(now);
        Items(tools.Inspect(file).Result);
        var first = Page0(tools.WorkbookChanges(file).Result);
        Check(first.TryGetProperty("note", out _) && first.GetProperty("versions").GetArrayLength() == 0 && history.Versions(file).Count == 1, "the first version read is kept, and there is nothing to compare it with yet");
        byte[] stored = File.ReadAllBytes(history.Versions(file)[0].File);
        Check(stored.Length < 4000 && !System.Text.Encoding.UTF8.GetString(stored).Contains("tracked", StringComparison.OrdinalIgnoreCase), "a stored version is small and encrypted, its path included");

        time = time.AddDays(2);
        File.Copy(now, file, true);
        var changes = Page0(tools.WorkbookChanges(file).Result);
        Check(changes.GetProperty("comparedWith").GetProperty("revision").GetString() == oldRevision
            && changes.GetProperty("result").GetProperty("items").GetRawText() == Items(tools.Compare(old, now, mode: "rows").Result).GetRawText(), "after the file was overwritten, workbook_changes equals comparing both files");
        var page = Page0(tools.WorkbookChanges(file, pageSize: 2).Result).GetProperty("result").GetProperty("pagination");
        Check(Page0(tools.WorkbookChanges(file, pageSize: 2, continuation: page.GetProperty("next").GetString()).Result).GetProperty("result").GetProperty("items").GetArrayLength() == 2, "changes are paged");
        Error(tools.WorkbookChanges(file, since: "yesterday").Result, "invalid_input", "since must be a date or revision");
        Error(tools.WorkbookChanges(file, since: "sha256:" + new string('0', 64)).Result, "invalid_input", "an unknown revision is refused");

        // Back to the old contents, then a third version: since picks a date or a revision.
        time = time.AddDays(2);
        File.Copy(old, file, true);
        Items(tools.Read(file, ranges: [new("Same", "A1:B2")]).Result);
        time = time.AddDays(2);
        string third = ChangeBook(Path.Combine(directory, "changes-third.xlsx"), ("Same", ChangeRow(1, false, "A", "B") + ChangeRow(2, false, "#1", "y"), "visible"));
        File.Copy(third, file, true);
        string? Since(string? since) => Page0(tools.WorkbookChanges(file, since: since, sheets: ["Same"]).Result).GetProperty("comparedWith").GetProperty("revision").GetString();
        Check(Since(null) == oldRevision && Since(newRevision[..20]) == newRevision && Since("2026-12-04") == newRevision && Since("2020-01-01") == newRevision, "since chooses a version by revision or date, by default the last different one");
        Check(history.Versions(file).Count == 3 && history.Versions(file).All(v => v.ReadUtc > new DateTime(2026, 12, 2, 0, 0, 0, DateTimeKind.Utc)), "only the newest versions of a file are kept");

        // Age: earlier versions go after 30 days, the latest after 180 days without a read.
        Items(tools.Inspect(old).Result);
        time = time.AddDays(31);
        history.Prune();
        Check(history.Versions(file).Count == 1 && history.Versions(old).Count == 1, "after 30 days only the latest version of each file is left");
        time = time.AddDays(100);
        Items(tools.Inspect(old).Result);
        time = time.AddDays(100);
        history.Prune();
        Check(history.Versions(file).Count == 0 && history.Versions(old).Count == 1 && Directory.EnumerateDirectories(store).Count() == 1, "a file not read for 180 days leaves the history; a read keeps it");

        // Size, foreign files, damaged entries, off and clear.
        Items(tools.Inspect(now).Result);
        string foreign = Path.Combine(Path.GetDirectoryName(history.Versions(now)[0].File)!, "keep.txt");
        File.WriteAllText(foreign, "not Folira's");
        time = time.AddDays(1);
        Items(tools.Inspect(third).Result);
        long largest = Directory.EnumerateFiles(store, "*.fwh", SearchOption.AllDirectories).Max(f => new FileInfo(f).Length);
        new WorkbookHistory(store, new HistoryLimits(TotalBytes: largest), () => time).Prune();
        Check(history.Versions(third).Count == 1 && history.Versions(old).Count == 0 && File.Exists(foreign), "above the size limit the least recently read versions go first; other files stay");
        string entry = history.Versions(third)[0].File;
        File.WriteAllBytes(entry, [1, 2, 3]);
        Check(history.Versions(third).Count == 0 && JsonSerializer.SerializeToElement(history.Status()).GetProperty("unreadable").GetInt32() == 1 && Items(tools.Inspect(third).Result).GetArrayLength() == 1, "a damaged version is skipped and never fails a read");
        history.TurnOff();
        File.Copy(old, file, true);
        Items(tools.Inspect(file).Result);
        Check(history.Versions(file).Count == 0 && history.Clear(null) is (1, 0) && File.Exists(foreign) && File.Exists(file), "off keeps nothing new; clear deletes stored versions only");

        // The user's commands.
        var output = Console.Out;
        string Run(params string[] arguments)
        {
            using var text = new StringWriter();
            Console.SetOut(text);
            try { return HistoryCli.Run([.. arguments, "--dir", store]) == 0 ? text.ToString() : "failed"; }
            catch (FoliraException e) { return e.Code; }
            finally { Console.SetOut(output); }
        }
        Check(Run("on").Contains("\"state\": \"on\"", StringComparison.Ordinal) && history.Enabled && Items(tools.Inspect(now).Result).GetArrayLength() > 0 && Run("status").Contains("changes-new.xlsx", StringComparison.Ordinal), "history on takes effect in a running server, and status lists the workbooks");
        Check(Run("clear") == "confirmation_required" && Run("clear", old, "--yes").Contains("\"deleted\": 0", StringComparison.Ordinal) && Run("clear", now, "--yes").Contains("\"deleted\": 1", StringComparison.Ordinal) && File.Exists(now)
            && Run("off").Contains("\"state\": \"off\"", StringComparison.Ordinal) && !history.Enabled && Run("nonsense") == "invalid_arguments", "history clear needs --yes and can name one workbook; off turns it off");
    }

    static void CallToolChanges(Tools tools, string file, string source, out ModelContextProtocol.Protocol.CallToolResult result)
    {
        File.Copy(source, file, true);
        Items(tools.Inspect(file).Result);
        result = tools.WorkbookChanges(file).Result;
    }

    static JsonElement Page0(ModelContextProtocol.Protocol.CallToolResult result)
        => JsonDocument.Parse(result.Content.OfType<ModelContextProtocol.Protocol.TextContentBlock>().First().Text).RootElement.GetProperty("data").Clone();
}
