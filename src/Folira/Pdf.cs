using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace Folira;

public record ImageArtifact(string Path, uint Width, uint Height, uint PageCount);
public record PdfRasterization(uint PageCount, ImageArtifact[] Images);
public static class Pdf
{
    public const long MaxBytes = 32_000_000;
    static async Task<PdfDocument> Load(string input)
    {
        LongPath.RequirePdf(System.IO.Path.GetFullPath(input));
        if (new FileInfo(input).Length > MaxBytes) throw new FoliraException("pdf_limit", "PDF exceeds the 32 MB rendering limit.", "Export a smaller document.");
        try
        {
            var file = await StorageFile.GetFileFromPathAsync(System.IO.Path.GetFullPath(input));
            return await PdfDocument.LoadFromFileAsync(file);
        }
        catch (Exception e) when (e is not FoliraException)
        {
            throw new FoliraException("invalid_pdf", "Windows PDF could not load this PDF; corrupt, password-protected or unsupported PDFs are refused.", "Provide a valid unprotected local PDF. Folira does not fetch external content.");
        }
    }
    public static void Dimensions(int width, int height)
    {
        if (width is < 64 or > 2400 || height is < 64 or > 2400) throw new InputException("Image width and height must be 64..2400 pixels.");
    }
    public static async Task<uint> PageCountAsync(string input) => (await Load(input)).PageCount;
    public static Task<ImageArtifact> RenderAsync(string input, string output) => RenderAsync(input, output, 1, 1200, 2400);
    public static async Task<ImageArtifact> RenderAsync(string input, string output, int pageNumber, int maxWidth, int maxHeight, CancellationToken ct = default)
    {
        Dimensions(maxWidth, maxHeight); ct.ThrowIfCancellationRequested();
        var pdf = await Load(input); ValidatePages(pdf, [pageNumber]);
        return await RenderPage(pdf, output, pageNumber, maxWidth, maxHeight, ct);
    }
    public static async Task<PdfRasterization> RenderSelectedAsync(string input, string directory, int[] pages, int maxWidth, int maxHeight, CancellationToken ct)
    {
        Dimensions(maxWidth, maxHeight); ct.ThrowIfCancellationRequested();
        var pdf = await Load(input); ValidatePages(pdf, pages);
        var images = new List<ImageArtifact>();
        for (int i = 0; i < pages.Length; i++) images.Add(await RenderPage(pdf, System.IO.Path.Combine(directory, $"page-{i}.png"), pages[i], maxWidth, maxHeight, ct));
        ct.ThrowIfCancellationRequested();
        Capabilities.Record("pdf", true);
        return new(pdf.PageCount, images.ToArray());
    }
    static void ValidatePages(PdfDocument pdf, int[] pages)
    {
        if (pages.Any(p => p < 1 || p > pdf.PageCount)) throw new FoliraException("page_out_of_range", "Requested page is outside the PDF page count.", "Choose an explicit existing 1-based page number.");
    }
    static async Task<ImageArtifact> RenderPage(PdfDocument pdf, string output, int pageNumber, int maxWidth, int maxHeight, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        using var page = pdf.GetPage((uint)pageNumber - 1);
        if (page.Size.Width <= 0 || page.Size.Height <= 0) throw new InvalidDataException("Invalid PDF page dimensions");
        double scale = Math.Min(maxWidth / page.Size.Width, maxHeight / page.Size.Height);
        uint width = (uint)Math.Max(1, Math.Floor(page.Size.Width * scale)), height = (uint)Math.Max(1, Math.Floor(page.Size.Height * scale));
        for (int attempt = 0; attempt < 3; attempt++)
        {
            using var stream = new InMemoryRandomAccessStream();
            await page.RenderToStreamAsync(stream, new PdfPageRenderOptions { DestinationWidth = width, DestinationHeight = height });
            // Await the real WinRT operation before observing cancellation or deleting its files.
            ct.ThrowIfCancellationRequested(); stream.Seek(0);
            if (stream.Size > 8_000_000) throw new FoliraException("image_limit", "Rendered PNG exceeds the 8 MB inline limit.", "Reduce image dimensions.");
            using var reader = new DataReader(stream.GetInputStreamAt(0)); await reader.LoadAsync((uint)stream.Size);
            var data = new byte[(int)stream.Size]; reader.ReadBytes(data);
            if (data.Length < 24 || !data.AsSpan(0, 8).SequenceEqual(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }) || !data.AsSpan(12, 4).SequenceEqual("IHDR"u8)) throw new InvalidDataException("PDF renderer returned an invalid PNG header");
            uint actualWidth = System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(16, 4)), actualHeight = System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(20, 4));
            if (actualWidth == 0 || actualHeight == 0) throw new InvalidDataException("PNG has invalid dimensions");
            if (actualWidth <= maxWidth && actualHeight <= maxHeight)
            {
                await File.WriteAllBytesAsync(output, data, ct);
                return new(output, actualWidth, actualHeight, pdf.PageCount);
            }
            // Windows PDF destination units can be affected by display scaling.
            // Enforce the bound on actual IHDR pixels, with a bounded retry count.
            double correction = Math.Min((double)maxWidth / actualWidth, (double)maxHeight / actualHeight);
            width = (uint)Math.Max(1, Math.Floor(width * correction)); height = (uint)Math.Max(1, Math.Floor(height * correction));
        }
        throw new FoliraException("image_dimensions", "Windows PDF could not produce a PNG within the requested pixel bounds.", "Try smaller dimensions on this Windows display configuration.");
    }
}
