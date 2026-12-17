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

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
