namespace Folira;

// Selection bounds for native Excel reads and the internal worker protocol bound.
// MCP responses stay paged by maxPageBytes and below Contract.MaxJsonBytes; only the
// worker-to-server line and the retained continuation observation may be larger.
//
// Measured on the synthetic fixture with a warm owned Excel (native-read-limit-test):
// plain reads cost about 0.08 ms per cell (5,000 cells: 0.42 s, 0.98 MB observation),
// appearance reads about 2.8 ms per cell (1,000 cells: 2.8 s, 0.44 MB). The old 512 KB
// worker line bound would already fail at roughly 2,600 plain cells.
internal static class NativeReadLimits
{
    public const int MaxCells = 5_000;
    public const int MaxAppearanceCells = 1_000;
    public const int MaxRecalculationCells = 200;
    // Up to four retained observations (NativeReadCache) can each use this much memory.
    public const int MaxWorkerLineBytes = 4_000_000;

    public static void Check(long cells, bool appearance, bool recalculation)
    {
        int limit = recalculation ? MaxRecalculationCells : appearance ? MaxAppearanceCells : MaxCells;
        if (cells > limit)
            throw new FoliraException("selection_limit",
                $"Native selection is limited to {limit} cells for this request ({MaxCells} plain, {MaxAppearanceCells} with appearance, {MaxRecalculationCells} selected recalculation values).",
                "Select a smaller rectangle, or split the range into several native reads.");
    }
}
