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

    [Fact]
    public void SplitCoverPartsPdf_SupportsFrontBackBothAndDuplex()
    {
        string src = CreateSamplePdf(6);

        // Front cover 1-sided -> 1 front, 5 body, null back
        var (f1, b1, bk1) = _pdf.SplitCoverPartsPdf(src, _tempDir, "m1_1s", coverMode: 1, coverDuplex: 0);
        Assert.Equal(1, _pdf.GetPageCount(f1!));
        Assert.Equal(5, _pdf.GetPageCount(b1!));
        Assert.Null(bk1);

        // Back cover 2-sided -> null front, 4 body, 2 back
        var (f2, b2, bk2) = _pdf.SplitCoverPartsPdf(src, _tempDir, "m4_2s", coverMode: 4, coverDuplex: 1);
        Assert.Null(f2);
        Assert.Equal(4, _pdf.GetPageCount(b2!));
        Assert.Equal(2, _pdf.GetPageCount(bk2!));

        // Front + Back 2-sided -> 2 front, 2 body, 2 back
        var (f3, b3, bk3) = _pdf.SplitCoverPartsPdf(src, _tempDir, "m2_2s", coverMode: 2, coverDuplex: 1);
        Assert.Equal(2, _pdf.GetPageCount(f3!));
        Assert.Equal(2, _pdf.GetPageCount(b3!));
        Assert.Equal(2, _pdf.GetPageCount(bk3!));
    }

    [Fact]
    public void RenderPageToPngBytes_ReturnsValidPng_And_ParsePageRangesWorks()
    {
        string src = CreateSamplePdf(6);
        byte[] png = _pdf.RenderPageToPngBytes(src, 0, 96);

        Assert.True(png.Length > 100);
        // PNG magic signature: 89 50 4E 47
        Assert.Equal(0x89, png[0]);
        Assert.Equal(0x50, png[1]);
        Assert.Equal(0x4E, png[2]);
        Assert.Equal(0x47, png[3]);

        var (pages, err) = PdfProcessingService.ParsePageRangesStrict("1-2, 5", 6);
        Assert.Null(err);
        Assert.Equal([1, 2, 5], pages);

        string rangeOut = Path.Combine(_tempDir, "range.pdf");
        _pdf.ExtractPagesToNewPdf(src, rangeOut, pages);
        Assert.Equal(3, _pdf.GetPageCount(rangeOut));
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
