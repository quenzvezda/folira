using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;

namespace Folira;

// Worker side of restructure_workbook. It runs on the worker STA thread inside the
// private, proven-owned Excel application. Lifecycle, timeout and recovery remain
// with the NativeExcel coordinator; this code only edits the disposable copy.
public static partial class NativeExcelWorker
{
    const int ExcelApplicationError = unchecked((int)0x800A03EC);
    const int MaxErrorAreas = 10_000;
    const int MaxClassifiedCells = 1_000_000;
    const int MaxReportedErrors = 200;
    const int MaxReportedFormulaChars = 1024;

    // Holds request-scoped COM wrappers and releases them in reverse order.
    sealed class ComScope : IDisposable
    {
        readonly List<object> held = [];

        public dynamic Keep(object value)
        {
            held.Add(value);
            return value;
        }

        public void Dispose()
        {
            for (int i = held.Count - 1; i >= 0; i--)
                Release(held[i]);
            held.Clear();
        }
    }

    sealed record Step(string Type, string? Sheet, string? Name, string? Before, string? After, int Start, int Count, string? Range);
    sealed record ErrorArea(string Sheet, int Row, int Column, int Rows, int Columns);
    sealed record ErrorScan(double Count, List<ErrorArea> Areas, bool Complete);
    sealed record ErrorPick(string Sheet, int Row, int Column, bool? Introduced);

    static Step ParseStep(JsonElement operation)
    {
        string? Text(string name) =>
            operation.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String ? value.GetString() : null;
        int? Number(string name) =>
            operation.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.Number ? value.GetInt32() : null;

        return new Step(Text("type")!, Text("sheet"), Text("name"), Text("before"), Text("after"),
            Number("row") ?? Number("column") ?? 0, Number("count") ?? 1, Text("range"));
    }

    static object Restructure(object application, string path, JsonElement request, Dictionary<string, object> books, OwnedIdentity identity, ref string stage)
    {
        dynamic app = application;
        var clock = Stopwatch.StartNew();
        Step[] steps = request.GetProperty("operations").EnumerateArray().Select(ParseStep).ToArray();
        int saveCalculation = request.GetProperty("saveCalculation").GetInt32();
        if (books.ContainsKey(path))
            throw new InvalidOperationException("The restructure copy is already open");

        using var scope = new ComScope();
        dynamic workbooks = scope.Keep((object)app.Workbooks);
        object opened = workbooks.Open(path, UpdateLinks: 0, ReadOnly: false, IgnoreReadOnlyRecommended: true,
            AddToMru: false, Notify: false, CorruptLoad: 0);
        // Registered so the worker's failure path closes it without saving.
        books.Add(path, opened);
        dynamic workbook = opened;
        double openMs = clock.Elapsed.TotalMilliseconds;

        stage = "baseline-calculate";
        CalculateFully(application);
        stage = "baseline-scan";
        ErrorScan baseline = ScanErrors(opened, scope);

        object? refusal = null;
        var applied = new List<object>();
        var notes = new List<object>();
        for (int i = 0; i < steps.Length && refusal is null; i++)
        {
            stage = "apply-" + i;
            try
            {
                refusal = Apply(application, opened, steps[i], i, scope, notes);
                if (refusal is null)
                    applied.Add(new { index = i, type = steps[i].Type });
            }
            catch (COMException e) when (e.HResult == ExcelApplicationError)
            {
                // An ordinary Excel refusal (table, array formula, PivotTable, data at the
                // sheet edge). The copy is discarded unsaved; the application stays usable.
                refusal = new { operationIndex = i, type = steps[i].Type, code = "excel_refused_operation", hresult = e.HResult };
            }
        }
        if (refusal is not null)
        {
            stage = "discard";
            workbook.Close(false);
            books.Remove(path);
            Release(opened);
            return new { success = true, refusal };
        }

        stage = "calculate";
        CalculateFully(application);
        stage = "scan-errors";
        ErrorScan after = ScanErrors(opened, scope);
        stage = "classify-errors";
        var (picks, introducedCount, classification) = Classify(steps, baseline, after);
        List<object> errors = Describe(opened, picks);
        List<object> sheets = SheetList(opened);

        stage = "save";
        try
        {
            app.Calculation = saveCalculation;
            workbook.Save();
        }
        finally { app.Calculation = -4135; }
        stage = "close";
        workbook.Close(false);
        books.Remove(path);
        Release(opened);

        stage = "result";
        using var native = identity.Open();
        return new
        {
            success = true,
            operations = applied,
            notes,
            sheets,
            formulaErrors = errors,
            formulaErrorCount = (long)after.Count,
            formulaErrorsTruncated = after.Count > errors.Count,
            introducedFormulaErrorCount = introducedCount,
            baselineFormulaErrorCount = (long)baseline.Count,
            errorClassification = classification,
            openMs,
            elapsedMs = clock.Elapsed.TotalMilliseconds,
            officeIdentity = identity,
            officeWorkingSetBytes = native?.WorkingSet64,
            macrosDisabled = (int)app.AutomationSecurity == 3,
            externalLinkUpdatesDisabled = !(bool)app.AskToUpdateLinks,
            calculation = "CalculateFullRebuild before and after the operations; no refresh or link update"
        };
    }

    static void CalculateFully(object application)
    {
        dynamic app = application;
        app.CalculateFullRebuild();
        var waiting = Stopwatch.StartNew();
        int state = (int)app.CalculationState;
        while (state != 0 && waiting.Elapsed < TimeSpan.FromSeconds(10))
        {
            Thread.Sleep(50);
            state = (int)app.CalculationState;
        }
        if (state != 0)
            throw new InvalidOperationException("Calculation did not finish");
    }

    // Returns a refusal object, or null when the operation was applied.
    static object? Apply(object application, object book, Step step, int index, ComScope scope, List<object> notes)
    {
        dynamic app = application;
        dynamic workbook = book;
        dynamic sheets = scope.Keep((object)workbook.Sheets);
        switch (step.Type)
        {
            case "addSheet":
                {
                    dynamic added;
                    if (step.Before is not null)
                        added = sheets.Add(Before: scope.Keep((object)sheets[step.Before]));
                    else if (step.After is not null)
                        added = sheets.Add(After: scope.Keep((object)sheets[step.After]));
                    else
                        added = sheets.Add(After: scope.Keep((object)sheets[(int)sheets.Count]));
                    scope.Keep((object)added);
                    added.Name = step.Name;
                    return null;
                }
            case "renameSheet":
                {
                    dynamic target = scope.Keep((object)sheets[step.Sheet]);
                    target.Name = step.Name;
                    return null;
                }
            case "deleteSheet":
                {
                    dynamic target = scope.Keep((object)sheets[step.Sheet]);
                    target.Delete();
                    return null;
                }
            case "moveSheet":
                {
                    dynamic target = scope.Keep((object)sheets[step.Sheet]);
                    if (step.Before is not null)
                        target.Move(Before: scope.Keep((object)sheets[step.Before]));
                    else
                        target.Move(After: scope.Keep((object)sheets[step.After]));
                    return null;
                }
        }

        dynamic worksheets = scope.Keep((object)workbook.Worksheets);
        dynamic sheet = scope.Keep((object)worksheets[step.Sheet]);
        switch (step.Type)
        {
            case "insertRows":
            case "deleteRows":
                {
                    dynamic rows = scope.Keep((object)sheet.Range[$"{step.Start}:{step.Start + step.Count - 1}"]);
                    if (step.Type == "insertRows") rows.Insert(-4121); // xlShiftDown
                    else rows.Delete(-4162); // xlShiftUp
                    return null;
                }
            case "insertColumns":
            case "deleteColumns":
                {
                    string first = ReadingPackage.Column(step.Start), last = ReadingPackage.Column(step.Start + step.Count - 1);
                    dynamic columns = scope.Keep((object)sheet.Range[$"{first}:{last}"]);
                    if (step.Type == "insertColumns") columns.Insert(-4161); // xlShiftToRight
                    else columns.Delete(-4159); // xlShiftToLeft
                    return null;
                }
            case "mergeCells":
                {
                    dynamic area = scope.Keep((object)sheet.Range[step.Range]);
                    dynamic cells = scope.Keep((object)area.Cells);
                    dynamic anchor = scope.Keep((object)cells.Item[1, 1]);
                    dynamic functions = scope.Keep((object)app.WorksheetFunction);
                    // With alerts disabled Excel would silently keep only the top-left value.
                    double filled = (double)functions.CountA(area);
                    double anchorFilled = (double)functions.CountA(anchor);
                    if (filled - anchorFilled > 0)
                        return new { operationIndex = index, type = step.Type, code = "merge_would_discard" };
                    area.Merge();
                    return null;
                }
            case "unmergeCells":
                {
                    dynamic area = scope.Keep((object)sheet.Range[step.Range]);
                    area.UnMerge();
                    return null;
                }
            case "autoFitRows":
            case "autoFitColumns":
                {
                    bool rows = step.Type == "autoFitRows";
                    string address = rows ? $"{step.Start}:{step.Start + step.Count - 1}"
                        : $"{ReadingPackage.Column(step.Start)}:{ReadingPackage.Column(step.Start + step.Count - 1)}";
                    dynamic area = scope.Keep((object)sheet.Range[address]);
                    dynamic lines = scope.Keep((object)(rows ? area.Rows : area.Columns));
                    lines.AutoFit();
                    // Excel sizes rows and columns without looking at merged cells, so text in a
                    // merged area can stay cut off; MergeCells is false only when none is merged.
                    object merged = area.MergeCells;
                    if (merged is not false)
                        notes.Add(new { operationIndex = index, type = step.Type, code = "merged_cells_not_fitted", message = "Excel AutoFit ignores merged cells in these " + (rows ? "rows; set rows[].height with edit_workbook" : "columns; set columns[].width with edit_workbook") + " where merged text is cut off." });
                    return null;
                }
            default:
                throw new InvalidOperationException("Unsupported restructure operation");
        }
    }

    static ErrorScan ScanErrors(object book, ComScope scope)
    {
        dynamic workbook = book;
        dynamic worksheets = scope.Keep((object)workbook.Worksheets);
        int count = (int)worksheets.Count;
        double total = 0;
        var areas = new List<ErrorArea>();
        bool complete = true;
        for (int i = 1; i <= count; i++)
        {
            using var sheetScope = new ComScope();
            dynamic sheet = sheetScope.Keep((object)worksheets[i]);
            string name = (string)sheet.Name;
            dynamic cells = sheetScope.Keep((object)sheet.Cells);
            dynamic errors;
            try { errors = sheetScope.Keep((object)cells.SpecialCells(-4123, 16)); } // formulas with errors
            catch (COMException e) when (e.HResult == ExcelApplicationError) { continue; } // none
            total += (double)errors.CountLarge;
            dynamic parts = sheetScope.Keep((object)errors.Areas);
            int partCount = (int)parts.Count;
            for (int a = 1; a <= partCount; a++)
            {
                if (areas.Count >= MaxErrorAreas)
                {
                    complete = false;
                    break;
                }
                using var areaScope = new ComScope();
                dynamic area = areaScope.Keep((object)parts[a]);
                dynamic rows = areaScope.Keep((object)area.Rows);
                dynamic columns = areaScope.Keep((object)area.Columns);
                areas.Add(new(name, (int)area.Row, (int)area.Column, (int)rows.Count, (int)columns.Count));
            }
        }
        return new(total, areas, complete);
    }

    static long CellKey(int row, int column) => ((long)row << 15) | (uint)column;

    // Maps a cell of the restructured workbook back to its location before the
    // operations. Cells in inserted rows/columns or added sheets have no origin.
    static (string Sheet, int Row, int Column)? Origin(Step[] steps, string sheet, int row, int column)
    {
        for (int i = steps.Length - 1; i >= 0; i--)
        {
            Step step = steps[i];
            bool same = step.Sheet is not null && step.Sheet.Equals(sheet, StringComparison.OrdinalIgnoreCase);
            switch (step.Type)
            {
                case "addSheet" when step.Name!.Equals(sheet, StringComparison.OrdinalIgnoreCase):
                    return null;
                case "renameSheet" when step.Name!.Equals(sheet, StringComparison.OrdinalIgnoreCase):
                    sheet = step.Sheet!;
                    break;
                case "insertRows" when same:
                    if (row >= step.Start + step.Count) row -= step.Count;
                    else if (row >= step.Start) return null;
                    break;
                case "deleteRows" when same:
                    if (row >= step.Start) row += step.Count;
                    break;
                case "insertColumns" when same:
                    if (column >= step.Start + step.Count) column -= step.Count;
                    else if (column >= step.Start) return null;
                    break;
                case "deleteColumns" when same:
                    if (column >= step.Start) column += step.Count;
                    break;
            }
        }
        return (sheet, row, column);
    }

    // An error is "introduced" when its cell had no formula error in the baseline
    // calculation, after following the cell back through the structural operations.
    static (List<ErrorPick> Picks, long? IntroducedCount, string Classification) Classify(Step[] steps, ErrorScan baseline, ErrorScan after)
    {
        static long Cells(ErrorScan scan) => scan.Areas.Sum(a => (long)a.Rows * a.Columns);
        string? limitation = null;
        if (!baseline.Complete || !after.Complete)
            limitation = "more than " + MaxErrorAreas + " error areas";
        else if (Cells(baseline) > MaxClassifiedCells || Cells(after) > MaxClassifiedCells)
            limitation = "more than " + MaxClassifiedCells + " error cells";

        Dictionary<string, HashSet<long>>? known = null;
        if (limitation is null)
        {
            known = new(StringComparer.OrdinalIgnoreCase);
            foreach (var area in baseline.Areas)
            {
                if (!known.TryGetValue(area.Sheet, out var set)) known[area.Sheet] = set = [];
                for (int r = area.Row; r < area.Row + area.Rows; r++)
                    for (int c = area.Column; c < area.Column + area.Columns; c++)
                        set.Add(CellKey(r, c));
            }
        }

        var introduced = new List<ErrorPick>();
        var existing = new List<ErrorPick>();
        long introducedCount = 0;
        foreach (var area in after.Areas)
        {
            for (int r = area.Row; r < area.Row + area.Rows; r++)
                for (int c = area.Column; c < area.Column + area.Columns; c++)
                {
                    if (known is null)
                    {
                        if (existing.Count >= MaxReportedErrors) break;
                        existing.Add(new(area.Sheet, r, c, null));
                        continue;
                    }
                    var origin = Origin(steps, area.Sheet, r, c);
                    bool isNew = origin is not { } o || !known.TryGetValue(o.Sheet, out var set) || !set.Contains(CellKey(o.Row, o.Column));
                    if (isNew)
                    {
                        introducedCount++;
                        if (introduced.Count < MaxReportedErrors) introduced.Add(new(area.Sheet, r, c, true));
                    }
                    else if (existing.Count < MaxReportedErrors)
                        existing.Add(new(area.Sheet, r, c, false));
                }
        }
        var picks = introduced.Concat(existing).Take(MaxReportedErrors).ToList();
        string classification = known is null
            ? "unavailable: " + limitation + "; introduced is null"
            : "complete: compared with a full recalculation of the unmodified copy, following each cell through the operations";
        return (picks, known is null ? null : introducedCount, classification);
    }

    static List<object> Describe(object book, List<ErrorPick> picks)
    {
        dynamic workbook = book;
        var result = new List<object>(picks.Count);
        using var scope = new ComScope();
        dynamic worksheets = scope.Keep((object)workbook.Worksheets);
        foreach (var pick in picks)
        {
            using var cellScope = new ComScope();
            dynamic sheet = cellScope.Keep((object)worksheets[pick.Sheet]);
            dynamic cells = cellScope.Keep((object)sheet.Cells);
            dynamic cell = cellScope.Keep((object)cells.Item[pick.Row, pick.Column]);
            object? value = cell.Value2;
            string formula = (string)cell.Formula;
            bool truncated = formula.Length > MaxReportedFormulaChars;
            result.Add(new
            {
                sheet = pick.Sheet,
                address = ReadingPackage.Column(pick.Column) + pick.Row,
                error = ErrorName(value) ?? (string)cell.Text,
                formula = truncated ? formula[..MaxReportedFormulaChars] : formula,
                formulaTruncated = truncated ? true : (bool?)null,
                introduced = pick.Introduced
            });
        }
        return result;
    }

    // COM marshals VT_ERROR cell values as HRESULT-style integers (0x800A0000 + xlErr).
    static string? ErrorName(object? value) => value is int code ? (code + 2146828288) switch
    {
        2000 => "#NULL!",
        2007 => "#DIV/0!",
        2015 => "#VALUE!",
        2023 => "#REF!",
        2029 => "#NAME?",
        2036 => "#NUM!",
        2042 => "#N/A",
        2043 => "#GETTING_DATA",
        2045 => "#SPILL!",
        2046 => "#CONNECT!",
        2047 => "#BLOCKED!",
        2048 => "#UNKNOWN!",
        2049 => "#FIELD!",
        2050 => "#CALC!",
        _ => null
    } : null;

    static List<object> SheetList(object book)
    {
        dynamic workbook = book;
        using var scope = new ComScope();
        dynamic sheets = scope.Keep((object)workbook.Sheets);
        int count = (int)sheets.Count;
        var result = new List<object>(count);
        for (int i = 1; i <= count; i++)
        {
            using var sheetScope = new ComScope();
            dynamic sheet = sheetScope.Keep((object)sheets[i]);
            string visibility = (int)sheet.Visible switch { -1 => "visible", 0 => "hidden", 2 => "veryHidden", _ => "unknown" };
            result.Add(new { name = (string)sheet.Name, visibility });
        }
        return result;
    }
}
