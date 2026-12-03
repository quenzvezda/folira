namespace Folira;

// Path-length rules shared by the access policy, raw Win32 handle calls and the routes
// that hand a path to Microsoft Office or Windows.Data.Pdf.
internal static class LongPath
{
    // Bounded below the 32,767-character Windows extended-path limit. The margin covers the
    // "\\?\" prefix and the checkpoint/staging names Folira derives next to a document.
    public const int MaxLength = 32_000;

    // NTFS, ReFS and exFAT limit each file or folder name to 255 characters.
    public const int MaxComponentLength = 255;

    // EXCEL.EXE and WINWORD.EXE (16.0.20625) declare no longPathAware manifest entry, so
    // Office is treated as limited to MAX_PATH (259 characters plus the terminator) for the
    // plain paths Folira passes over COM. Older Excel documentation states 218 characters,
    // but Excel 16.0.20625 has opened and saved a recalculation copy at a 252-character path.
    public const int MaxOfficeLength = 259;

    // Windows.Data.Pdf loads through StorageFile, which fails at MAX_PATH (260 characters),
    // also when the "\\?\" prefix is supplied.
    public const int MaxPdfLength = 259;

    const string TempAction = "Folira stages native and PDF work under the user temporary directory; point TEMP and TMP at a shorter local directory, then retry.";

    // folira.exe has no longPathAware manifest entry, so raw Win32 calls stay limited to
    // MAX_PATH even when the LongPathsEnabled policy is set. The extended "\\?\" form lifts
    // that limit and skips Win32 normalization; GetFullPath applies the same normalization
    // first, so a plain local path keeps its meaning. UNC and already-extended paths pass
    // through unchanged, exactly as before (the access policy refuses them for documents).
    public static string Win32(string path)
        => path.StartsWith(@"\\", StringComparison.Ordinal) ? path : @"\\?\" + Path.GetFullPath(path);

    public static FoliraException TooLong() => new(
        "path_too_long",
        $"Paths are limited to {MaxLength} characters, including the checkpoint and staging names Folira adds next to a document.",
        "Choose a shorter local path.");

    public static FoliraException ComponentTooLong() => new(
        "path_too_long",
        $"Each folder or file name is limited to {MaxComponentLength} characters.",
        "Shorten the folder or file name.");

    // Native previews, exports and doctor probes pass Office paths under the temporary directory.
    public static void RequireOfficeStage(string path) => RequireOffice(path, TempAction);

    // A native Excel request copies the workbook to ".folira-<id>\working-<id>.xlsx" under
    // the temporary directory (reads) or next to the requested output (recalculation), and
    // Excel opens and saves that copy. Check its length before Excel starts.
    public static void RequireExcelStaging(string parent, bool nextToOutput)
    {
        string id = new('0', 32);
        string staged = Path.Combine(parent, ".folira-" + id, "working-" + id + ".xlsx");
        int excess = staged.Length - MaxOfficeLength;
        RequireOffice(staged, nextToOutput
            ? $"Excel recalculates a copy staged in a .folira folder next to the output before publishing it. Shorten the output folder path by at least {excess} characters, then move the result if needed."
            : TempAction);
    }

    public static void RequirePdf(string path)
    {
        if (path.Length > MaxPdfLength)
            throw new FoliraException("pdf_path_too_long", $"Windows.Data.Pdf would receive a {path.Length}-character path; it supports at most {MaxPdfLength}.", TempAction);
    }

    static void RequireOffice(string path, string action)
    {
        if (path.Length > MaxOfficeLength)
            throw new FoliraException("office_path_too_long", $"Microsoft Office would receive a {path.Length}-character path; Folira passes Office paths of at most {MaxOfficeLength} characters.", action);
    }
}
