namespace Folira;

// compare in formula mode compares the effective formula of each cell: stored text
// for normal formulas and shared masters, the derived text for shared followers. A filled
// down group therefore equals the same formulas stored individually. Followers that cannot
// be derived, and array/data-table formulas, keep the stored metadata comparison.
public sealed partial class WorkbookReader
{
    static object FormulaSignature(StoredCell cell)
    {
        if (cell.FormulaType is null)
            return new { formula = (string?)null };
        if (cell.FormulaType == "normal" || cell.FormulaType == "shared" && cell.FormulaReference is not null)
            return new { formula = cell.Formula, kind = "formula" };
        if (cell.FormulaType == "shared" && cell.DerivedFormula is not null)
            return new { formula = cell.DerivedFormula, kind = "formula" };
        return new { cell.Formula, cell.FormulaType, cell.FormulaReference, cell.SharedFormulaIndex };
    }

    static object? ComparedFormula(StoredCell cell)
    {
        if (cell.FormulaType is null)
            return null;
        // text stays (null: no formula text available); status is omitted when there is none.
        var compared = new Dictionary<string, object?>();
        if (cell.FormulaType == "shared" && cell.FormulaReference is null)
        {
            compared["text"] = cell.DerivedFormula;
            compared["derived"] = cell.DerivedFormula is not null;
            if (cell.DerivedFormulaStatus is not null) compared["status"] = cell.DerivedFormulaStatus;
            return compared;
        }
        compared["text"] = cell.Formula;
        compared["derived"] = false;
        return compared;
    }

    static object FormulaDifference(WorkbookReader left, RangeSelection a, string leftAddress, StoredCell leftCell, WorkbookReader right, RangeSelection b, string rightAddress, StoredCell rightCell) => new
    {
        left = new { sheet = a.Sheet, address = leftAddress, locator = left.Sheet(a.Sheet!).Part + "#" + leftAddress, cell = leftCell },
        right = new { sheet = b.Sheet, address = rightAddress, locator = right.Sheet(b.Sheet!).Part + "#" + rightAddress, cell = rightCell },
        mode = "formula",
        comparedFormulas = new { left = ComparedFormula(leftCell), right = ComparedFormula(rightCell) }
    };
}
