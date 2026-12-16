using PdfSharp.Drawing;
using PdfSharp.Pdf;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class PdfProcessingServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly PdfProcessingService _pdf = new();

    public PdfProcessingServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_pdf_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    private string CreateSamplePdf(int pageCount)
    {
        string path = Path.Combine(_tempDir, $"sample_{pageCount}.pdf");
        using var doc = new PdfDocument();
        for (int i = 1; i <= pageCount; i++)
        {
            var page = doc.AddPage();
            page.Width = XUnit.FromPoint(595);
            page.Height = XUnit.FromPoint(842);
            using var gfx = XGraphics.FromPdfPage(page);
            gfx.DrawRectangle(XBrushes.LightBlue, 40, 40, 200, 100);
        }
        doc.Save(path);
        return path;
    }

    [Fact]
    public void CreateBookletPdf_PadsToMultipleOf4_AndProducesHalfPages()
    {
        string src = CreateSamplePdf(5); // 5 pages -> pads to 8 pages -> 4 booklet sides (2 sheets)
        string outPdf = Path.Combine(_tempDir, "booklet.pdf");

        _pdf.CreateBookletPdf(src, outPdf, "A4");

        Assert.True(File.Exists(outPdf));
        Assert.Equal(4, _pdf.GetPageCount(outPdf));
    }

    [Fact]
    public void Create2UpPdf_HalvesPageCount()
    {
        string src = CreateSamplePdf(5); // 5 pages -> 3 2-Up pages
        string outPdf = Path.Combine(_tempDir, "2up.pdf");

        _pdf.Create2UpPdf(src, outPdf, "A4");

        Assert.True(File.Exists(outPdf));
        Assert.Equal(3, _pdf.GetPageCount(outPdf));
    }

    [Fact]
    public void SplitCoverAndBodyPdf_SplitsFrontAndBackCovers()
    {
        string src = CreateSamplePdf(6);
        string coverOut = Path.Combine(_tempDir, "cover.pdf");
        string bodyOut = Path.Combine(_tempDir, "body.pdf");

        var (c, b) = _pdf.SplitCoverAndBodyPdf(src, coverOut, bodyOut, coverMode: 2);

        Assert.NotNull(c);
        Assert.NotNull(b);
        Assert.Equal(2, _pdf.GetPageCount(c!));
        Assert.Equal(4, _pdf.GetPageCount(b!));
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
