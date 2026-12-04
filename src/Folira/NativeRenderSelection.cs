using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace Folira;

// Selection bounds and deep-selection isolation for native Excel render_range/export_pdf.
//
// Measured on the 100,000-row synthetic fixture: Excel's ExportAsFixedFormat time grows
// with the populated rows above the print area (about 84 s for 99,989 populated rows,
// 21 s for 49,999, 0.13 s when those rows are empty), roughly quadratically. Pagination
// itself is not the cost (PageSetup.Pages.Count returns in about 25 ms), and hiding those
// rows, fixing their heights or batching PrintCommunication does not help. Clearing the
// rows above the selection in the disposable snapshot, under manual calculation, bounds
// the export by the selection itself. Range.Copy into a fresh sheet was also fast but
// touches the system clipboard, so it is not used.
internal static class NativeRenderSelection
{
    public const int MaxCells = 10_000;
    // Selections that start on or above row 200 keep the original M5 path unchanged.
    public const int IsolationFirstRow = 201;
    const int ExcelApplicationError = unchecked((int)0x800A03EC);

    public const string IsolationMethod = "deep selection isolated: rows above it were cleared in the disposable snapshot under manual calculation after converting series of charts anchored in the selection to static values; the selection's values were verified unchanged after export; conditional formats and other content that depend on those rows can render differently";

    public static (int C1, int R1, int C2, int R2) Validate(string? range)
    {
        var match = Regex.Match(range ?? "", @"^([A-Z]{1,3})([1-9][0-9]{0,6}):([A-Z]{1,3})([1-9][0-9]{0,6})$");
        if (!match.Success) throw new InputException("range must be an uppercase rectangle such as A1:D10.");
        static int Column(string letters) => letters.Aggregate(0, (n, c) => n * 26 + c - 'A' + 1);
        int c1 = Column(match.Groups[1].Value), r1 = int.Parse(match.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture);
        int c2 = Column(match.Groups[3].Value), r2 = int.Parse(match.Groups[4].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (c2 > 16_384 || r2 > 1_048_576 || c1 > c2 || r1 > r2 || (long)(c2 - c1 + 1) * (r2 - r1 + 1) > MaxCells)
            throw new FoliraException("selection_limit", "Native Excel previews accept one rectangle inside the worksheet with at most 10000 cells.", "Choose an explicit top-left:bottom-right rectangle of at most 10000 cells.");
        return (c1, r1, c2, r2);
    }

    public static bool Isolated(string? range) => range is not null && Validate(range).R1 >= IsolationFirstRow;

    // Runs in the render worker on the immutable read-only snapshot, never on a source.
    // previousStaleFormat receives the option value to restore, even if a later step fails.
    public static void Isolate(object application, object worksheet, string range, List<object> refs, ref object? previousStaleFormat)
    {
        var selection = Validate(range);
        previousStaleFormat = DisableStaleFormatting(application);
        FreezeCharts(worksheet, selection, refs);
        ClearRowsAbove(application, worksheet, selection.R1, refs);
    }

    const int MaxFrozenCharts = 64;

    // Charts anchored in the selection may read rows that isolation clears. Their series
    // are converted to static values first; a series Excel cannot convert keeps its range.
    static void FreezeCharts(object worksheet, (int C1, int R1, int C2, int R2) selection, List<object> refs)
    {
        dynamic sheet = worksheet;
        dynamic Keep(object value) { refs.Add(value); return value; }
        dynamic charts = Keep((object)sheet.ChartObjects());
        int count = Math.Min((int)charts.Count, MaxFrozenCharts);
        for (int i = 1; i <= count; i++)
        {
            dynamic chartObject = Keep((object)charts.Item(i));
            dynamic topLeft = Keep((object)chartObject.TopLeftCell);
            dynamic bottomRight = Keep((object)chartObject.BottomRightCell);
            if ((int)bottomRight.Row < selection.R1 || (int)topLeft.Row > selection.R2 || (int)bottomRight.Column < selection.C1 || (int)topLeft.Column > selection.C2)
                continue;
            dynamic chart = Keep((object)chartObject.Chart);
            dynamic series = Keep((object)chart.SeriesCollection());
            int seriesCount = (int)series.Count;
            for (int s = 1; s <= seriesCount; s++)
            {
                dynamic item = Keep((object)series.Item(s));
                try
                {
                    object values = item.Values, categories = item.XValues;
                    item.Values = values;
                    item.XValues = categories;
                }
                catch (COMException) { }
            }
        }
    }

    static void ClearRowsAbove(object application, object worksheet, int firstRow, List<object> refs)
    {
        dynamic app = application;
        dynamic sheet = worksheet;
        // Keep the observed values: no recalculation may follow from clearing precedents.
        app.Calculation = -4135; // xlCalculationManual
        dynamic above = sheet.Range[$"1:{firstRow - 1}"];
        refs.Add((object)above);
        try { above.Clear(); }
        catch (COMException e) when (e.HResult == ExcelApplicationError)
        {
            throw new FoliraException("selection_boundary", "A merged area, array formula or similar structure crosses the top edge of this deep selection, so it cannot be isolated for rendering.", "Start the selection at the first row of that structure, or choose a selection that does not cross it.");
        }
    }

    // Excel 365 draws stale formula results with strikethrough under manual calculation
    // ("Format Stale Values"). Clearing precedents marks dependents stale although their
    // values are unchanged, so the option is switched off for the isolated export and
    // restored before Quit. Returns null when this Excel version has no such option.
    static object? DisableStaleFormatting(object application)
    {
        dynamic app = application;
        try
        {
            object previous = app.FormatStaleValues;
            app.FormatStaleValues = false;
            return previous;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return null; }
        catch (COMException) { return null; }
    }

    public static void RestoreStaleFormatting(object application, object previous)
    {
        dynamic app = application;
        app.FormatStaleValues = previous;
    }

    // Value2 arrays hold doubles, strings, booleans and VT_ERROR integers.
    public static bool SameValues(object? before, object? after)
    {
        if (before is Array a && after is Array b)
        {
            if (a.Rank != b.Rank || a.Length != b.Length) return false;
            var left = a.Cast<object?>().GetEnumerator();
            var right = b.Cast<object?>().GetEnumerator();
            while (left.MoveNext() && right.MoveNext())
                if (!Equals(left.Current, right.Current)) return false;
            return true;
        }
        return Equals(before, after);
    }
}
