using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class WinDriverServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly PdfProcessingService _pdf = new();
    private readonly WinDriverService _winDriver;

    public WinDriverServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_drv_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        _winDriver = new WinDriverService(_pdf);
    }

    [Fact]
    public void ListPrinters_And_InspectCapabilities_And_UpdateDevMode_Works()
    {
        var printers = _winDriver.ListWindowsPrinters(forceRefresh: true);
        Assert.NotNull(printers);

        if (printers.Count > 0)
        {
            string target = printers[0].WindowsName;
            var caps = _winDriver.GetPrinterCapabilities(target, forceRefresh: true);
            Assert.Equal(target, caps.PrinterName);
            Assert.NotNull(caps.DefaultDevModeBytes);

            var updated = _winDriver.UpdateDevModeBytes(target, caps.DefaultDevModeBytes, new DevModeOverrides
            {
                Copies = 3,
                Duplex = 1,
                Color = 0
            });
            Assert.NotNull(updated);
            Assert.Equal(caps.DefaultDevModeBytes!.Length, updated!.Length);

            var parsed = WinDriverService.ParseDevModeBytes(updated, caps);
            Assert.Equal(3, parsed.Copies);
        }
    }

    [Fact]
    public void CreateSampleTestPdf_GeneratesTwoValidPages()
    {
        string outPdf = Path.Combine(_tempDir, "sample_test.pdf");
        Win32PrintService.CreateSampleTestPdf(outPdf);

        Assert.True(File.Exists(outPdf));
        Assert.Equal(2, _pdf.GetPageCount(outPdf));
    }

    [Fact]
    public void ConvertBgr24ToGrayscaleInPlace_ConvertsColorPixelsToMonochrome()
    {
        // 2x1 BGR24 image: stride = ((2*3 + 3) / 4) * 4 = 8 bytes
        byte[] bgr = new byte[8];
        // Pixel 0: pure red (B=0, G=0, R=255) -> gray = (77 * 255) >> 8 = 76
        bgr[0] = 0; bgr[1] = 0; bgr[2] = 255;
        // Pixel 1: pure green (B=0, G=255, R=0) -> gray = (150 * 255) >> 8 = 149
        bgr[3] = 0; bgr[4] = 255; bgr[5] = 0;

        WinDriverService.ConvertBgr24ToGrayscaleInPlace(bgr, 2, 1);

        Assert.Equal(bgr[0], bgr[1]);
        Assert.Equal(bgr[1], bgr[2]);
        Assert.Equal(76, bgr[0]);

        Assert.Equal(bgr[3], bgr[4]);
        Assert.Equal(bgr[4], bgr[5]);
        Assert.Equal(149, bgr[3]);
    }

    [Fact]
    public void UpdateDevModeBytes_AppliesPaperAndOrientationOverrides()
    {
        var printers = _winDriver.ListWindowsPrinters(forceRefresh: true);
        if (printers.Count == 0) return;

        string target = printers.FirstOrDefault(p => p.WindowsName.Contains("PDF", StringComparison.OrdinalIgnoreCase))?.WindowsName
            ?? printers[0].WindowsName;
        var caps = _winDriver.GetPrinterCapabilities(target, forceRefresh: true);
        if (caps.DefaultDevModeBytes == null) return;

        var a4Paper = caps.Papers.FirstOrDefault(p => p.Canonical == "A4");
        int targetPaperCode = a4Paper?.Code ?? 9;

        var updated = _winDriver.UpdateDevModeBytes(target, caps.DefaultDevModeBytes, new DevModeOverrides
        {
            PaperCode = targetPaperCode,
            Orientation = "landscape",
            Color = 0
        });

        Assert.NotNull(updated);
        var parsed = WinDriverService.ParseDevModeBytes(updated, caps);
        Assert.Equal(targetPaperCode, parsed.PaperCode);
        Assert.Equal("landscape", parsed.Orientation);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
