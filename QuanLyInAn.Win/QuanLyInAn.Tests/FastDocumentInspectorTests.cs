using System.IO.Compression;
using System.Text;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class FastDocumentInspectorTests : IDisposable
{
    private readonly string _tempDir;
    private readonly FastDocumentInspector _inspector;

    public FastDocumentInspectorTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_fast_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        _inspector = new FastDocumentInspector(new PdfProcessingService());
    }

    [Fact]
    public void InspectFast_ReadsDocxPageCount_FromZipMetadata_Instantly()
    {
        string docxPath = Path.Combine(_tempDir, "DeThi.docx");
        using (var fs = new FileStream(docxPath, FileMode.Create))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            var entry = zip.CreateEntry("docProps/app.xml");
            using var writer = new StreamWriter(entry.Open(), Encoding.UTF8);
            writer.Write("""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
                  <Pages>7</Pages>
                </Properties>
                """);
        }

        var result = _inspector.InspectFast(docxPath);
        Assert.True(result.IsOfficeFile);
        Assert.Equal(7, result.PageCount);
        Assert.True(result.NeedsPdfForPreview);
    }

    [Fact]
    public void InspectFast_CountsPptxSlides_Accurately()
    {
        string pptxPath = Path.Combine(_tempDir, "BaiGiang.pptx");
        using (var fs = new FileStream(pptxPath, FileMode.Create))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            for (int i = 1; i <= 5; i++)
            {
                var entry = zip.CreateEntry($"ppt/slides/slide{i}.xml");
                using var writer = new StreamWriter(entry.Open(), Encoding.UTF8);
                writer.Write("<p:sld />");
            }
        }

        var result = _inspector.InspectFast(pptxPath);
        Assert.True(result.IsOfficeFile);
        Assert.Equal(5, result.PageCount);
        Assert.True(result.IsExactPageCount);
    }

    [Theory]
    [InlineData("a.docx", true)]
    [InlineData("b.xlsx", true)]
    [InlineData("c.pptx", true)]
    [InlineData("d.pdf", false)]
    [InlineData("e.png", false)]
    public void IsOfficeFile_DetectsExtensionsCorrectly(string fileName, bool expected)
    {
        Assert.Equal(expected, FastDocumentInspector.IsOfficeFile(fileName));
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
