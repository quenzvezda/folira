using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace Folira;

public record ImageArtifact(string Path, uint Width, uint Height, uint PageCount);
public static class Pdf
{
    public static async Task<ImageArtifact> RenderAsync(string input, string output)
    {
        var file = await StorageFile.GetFileFromPathAsync(System.IO.Path.GetFullPath(input));
        var pdf = await PdfDocument.LoadFromFileAsync(file);
        using var page = pdf.GetPage(0);
        uint width = 1200, height = (uint)Math.Round(page.Size.Height / page.Size.Width * width);
        if (height > 2400)
        {
            height = 2400;
            width = (uint)Math.Round(page.Size.Width / page.Size.Height * height);
        }

        using var stream = new InMemoryRandomAccessStream();
        await page.RenderToStreamAsync(stream, new PdfPageRenderOptions { DestinationWidth = width, DestinationHeight = height });
        stream.Seek(0);
        using var reader = new DataReader(stream.GetInputStreamAt(0));
        if (stream.Size > 8_000_000)
            throw new IOException("Rendered PNG exceeds 8 MB");
        await reader.LoadAsync((uint)stream.Size);
        var data = new byte[(int)stream.Size];
        reader.ReadBytes(data);
        await File.WriteAllBytesAsync(output, data);
        return new(output, width, height, pdf.PageCount);
    }
}
