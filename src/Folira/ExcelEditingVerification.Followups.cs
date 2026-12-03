using System.Text;
using System.Text.Json;

namespace Folira;

// Goal 6: compare_ranges formula mode on shared followers; single-pass search_values.
public static partial class ExcelEditingVerification
{
    static object FollowupChecks(string directory, Tools tools)
    {
        string shared = Path.Combine(directory, "compare-shared.xlsx");
        SharedFormulaWorkbook().Write(shared);
        var individual = SharedFormulaWorkbook();
        var sheet = new StringBuilder(individual["xl/worksheets/sheet1.xml"]);
        for (int r = 2; r <= 6; r++)
        {
            string stored = System.Text.RegularExpressions.Regex.Match(sheet.ToString(), $"<c r=\"B{r}\">.*?</c>").Value;
            sheet.Replace(stored, FormulaCell("B" + r, null, $"A{r}*{(r == 4 ? 11 : 10)}", 10 * (r - 1)));
        }
        individual["xl/worksheets/sheet1.xml"] = sheet.ToString();
        string plain = Path.Combine(directory, "compare-individual.xlsx");
        individual.Write(plain);
        JsonElement Differences(string range) => Data(tools.CompareRanges(shared, new("Fill", range), plain, new("Fill", range), "formula")).GetProperty("result").GetProperty("items");
        var differences = Differences("B2:B6");
        Check(differences.GetArrayLength() == 1 && differences[0].GetProperty("left").GetProperty("address").GetString() == "B4",
            "formula mode compares a shared follower's derived formula with individually stored formulas: only the changed B4 differs");
        var compared = differences[0].GetProperty("comparedFormulas");
        Check(compared.GetProperty("left").GetProperty("text").GetString() == "A4*10" && compared.GetProperty("left").GetProperty("derived").GetBoolean() &&
            compared.GetProperty("right").GetProperty("text").GetString() == "A4*11" && !compared.GetProperty("right").GetProperty("derived").GetBoolean(),
            "the difference labels the follower's formula as derived and the stored one as stored");
        Check(Data(tools.CompareRanges(shared, new("Fill", "B2:B3"), shared, new("Fill", "B3:B4"), "formula")).GetProperty("result").GetProperty("items").GetArrayLength() == 2,
            "shifted followers still differ (A2*10 vs A3*10), so relative position stays significant");

        // Single-pass search: identical items to the original two-pass listing.
        string search = Path.Combine(directory, "search-single-pass.xlsx");
        var parts = SharedFormulaWorkbook();
        var rows = new StringBuilder();
        string filler = new('x', 1990);
        for (int r = 1; r <= 220; r++)
            rows.Append($"<row r=\"{r}\">{InlineCell("A" + r, "match " + r)}" + string.Concat(Enumerable.Range(2, 33).Select(c => InlineCell(ReadingPackage.Column(c) + r, filler + c))) + "</row>");
        parts["xl/worksheets/sheet1.xml"] = Xml($"<worksheet xmlns=\"{SNs}\"><sheetData>{rows}</sheetData></worksheet>");
        parts.Write(search);
        int compared2 = 0;
        using (var reader = new WorkbookReader(search))
            foreach (var (query, max, cells, chars) in new[] { ("match", 500, 8, 200), ("match", 50, 8, 200), ("match 1", 5000, 0, 16), ("match", 500, 32, 2000), ("nothing", 10, 8, 200) })
            {
                string single = JsonSerializer.Serialize(reader.SearchValues(null, query, "containsCaseInsensitive", null, cells, chars, max, default).ToArray());
                string twoPass = JsonSerializer.Serialize(reader.SearchValuesTwoPass(null, query, "containsCaseInsensitive", null, cells, chars, max, default).ToArray());
                if (single != twoPass)
                    throw new InvalidOperationException($"FAIL: single-pass search parity for {query}/{max}/{cells}/{chars}");
                compared2++;
            }
        Check(compared2 == 5, "single-pass search_values returns exactly the two-pass items, including truncation and the >8M-character buffer fallback (220 matches x 33 context cells x 2000 characters)");
        return new { formulaCompare = "derived followers compared", searchParityCases = compared2 };
    }
}
