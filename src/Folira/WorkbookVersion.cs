using System.Globalization;
using System.Text;
using static Folira.ReadingPackage;

namespace Folira;

// What compare mode=rows and workbook_changes compare of a workbook: the value, fill and image of
// every stored cell and the hidden rows, without the images themselves, styles or formulas. It is
// a small fraction of the file (kilobytes for a workbook of many megabytes of pictures), so the
// history can keep it for earlier versions (WorkbookHistory.cs).
//
// Kind: s text, n number, d date, time or duration (as read shows it), b boolean, e error,
// i image ("bytes:checksum:part"), u anything else, or '-' for a cell with a fill only.
public readonly record struct VersionCell(int Column, char Kind, string Text, string? Fill)
{
    // Equal contents have equal signatures: a picture is its bytes, whatever its part is called.
    public string Signature => Kind == '-' ? "" : Kind == 'i' ? "i" + Text[..Text.IndexOf(':', Text.IndexOf(':') + 1)] : Kind + Text;
}

public sealed record VersionRow(int Row, bool Hidden, VersionCell[] Cells);

public sealed record VersionSheet(string Name, string State, VersionRow[] Rows);

public sealed record WorkbookVersion(VersionSheet[] Sheets)
{
    public const int MaxCells = 500_000;
    public const long MaxCharacters = 50_000_000;
    const string Format = "FWV1";

    internal void Write(Stream stream)
    {
        using var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true);
        writer.Write(Format);
        writer.Write(Sheets.Length);
        foreach (var sheet in Sheets)
        {
            writer.Write(sheet.Name);
            writer.Write(sheet.State);
            writer.Write(sheet.Rows.Length);
            foreach (var row in sheet.Rows)
            {
                writer.Write(row.Row);
                writer.Write(row.Hidden);
                writer.Write(row.Cells.Length);
                foreach (var cell in row.Cells)
                {
                    writer.Write(cell.Column);
                    writer.Write((byte)cell.Kind);
                    writer.Write(cell.Text);
                    writer.Write(cell.Fill ?? "");
                }
            }
        }
    }

    internal static WorkbookVersion Read(Stream stream)
    {
        using var reader = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true);
        if (reader.ReadString() != Format) throw new InvalidDataException("Unknown workbook version format");
        int Count(int max) => reader.ReadInt32() is >= 0 and var n && n <= max ? n : throw new InvalidDataException("Workbook version bounds");
        var sheets = new VersionSheet[Count(HtmlSheets.MaxSheets)];
        for (int s = 0; s < sheets.Length; s++)
        {
            string name = reader.ReadString(), state = reader.ReadString();
            var rows = new VersionRow[Count(MaxCells)];
            for (int r = 0; r < rows.Length; r++)
            {
                int number = reader.ReadInt32();
                bool hidden = reader.ReadBoolean();
                var cells = new VersionCell[Count(MaxCells)];
                for (int c = 0; c < cells.Length; c++)
                    cells[c] = new(reader.ReadInt32(), (char)reader.ReadByte(), reader.ReadString(), reader.ReadString() is { Length: > 0 } fill ? fill : null);
                rows[r] = new(number, hidden, cells);
            }
            sheets[s] = new(name, state, rows);
        }
        return new(sheets);
    }
}

public sealed partial class WorkbookReader
{
    // sheets: the worksheets to take, all by default. Rows without a value, fill or picture are left out.
    public WorkbookVersion Version(CancellationToken ct, IReadOnlyCollection<string>? sheets = null)
    {
        int count = 0;
        long characters = 0;
        var result = new List<VersionSheet>();
        foreach (var sheet in Sheets.Where(s => sheets is null || sheets.Contains(s.Name)))
        {
            var rows = new List<VersionRow>();
            foreach (var (number, stored) in Rows(sheet.Name, ct))
            {
                var cells = new List<VersionCell>(stored.Count);
                foreach (var cell in stored)
                {
                    var (kind, text) = VersionValue(cell);
                    string? fill = cell.FillColor == White ? null : cell.FillColor;
                    if (kind == '-' && fill is null) continue;
                    if (++count > WorkbookVersion.MaxCells || (characters += text.Length) > WorkbookVersion.MaxCharacters)
                        throw new FoliraException("selection_limit", FormattableString.Invariant($"Comparing by rows covers at most {WorkbookVersion.MaxCells} cells and {WorkbookVersion.MaxCharacters} characters per workbook."), "Name the worksheets to compare in sheets, or compare ranges.");
                    cells.Add(new(Address(cell.Address).Col, kind, text, fill));
                }
                if (cells.Count > 0) rows.Add(new(number, IsHidden(sheet.Name, number), cells.ToArray()));
            }
            result.Add(new(sheet.Name, sheet.State, rows.ToArray()));
        }
        return new(result.ToArray());
    }

    // The same value rules as compare mode=value; text of white space only looks blank and counts as blank.
    static (char Kind, string Text) VersionValue(StoredCell cell)
    {
        if (cell.Image is { } image) return ('i', FormattableString.Invariant($"{image.Bytes}:{image.Checksum}:{image.Part}"));
        if (cell.Interpretation is not null) return ('d', cell.Interpretation);
        if (cell.Value is null) return ('-', "");
        return cell.ValueType switch
        {
            "string" => string.IsNullOrWhiteSpace(cell.Value) ? ('-', "") : ('s', cell.Value),
            "number" => ('n', decimal.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal number) ? number.ToString("G29", CultureInfo.InvariantCulture) : cell.Value),
            "boolean" => ('b', cell.Value),
            "error" => ('e', cell.Value),
            "iso-date" => ('d', cell.Value),
            _ => ('u', cell.Value),
        };
    }
}
