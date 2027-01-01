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

    [Fact]
    public void UpdateDevModeBytes_StapleRoundTrip_OnRicohIfInstalled()
    {
        var printers = _winDriver.ListWindowsPrinters(forceRefresh: true);
        var ricoh = printers.FirstOrDefault(p => p.WindowsName.Contains("RICOH MP 7503 PCL 6", StringComparison.OrdinalIgnoreCase));
        if (ricoh == null) return;

        var caps = _winDriver.GetPrinterCapabilities(ricoh.WindowsName, forceRefresh: true);
        Assert.True(caps.StapleSupported);
        Assert.NotNull(caps.DefaultDevModeBytes);

        // Apply A3 + Tray 2 + Simplex + 1 Staple Top Left + 3 copies + Collate
        var tray2 = caps.Bins.FirstOrDefault(b => b.Name.Replace(" ", "").Contains("Tray2", StringComparison.OrdinalIgnoreCase));
        var a3 = caps.Papers.FirstOrDefault(p => p.Canonical == "A3");
        int paperCode = a3?.Code ?? 8;
        int trayCode = tray2?.Code ?? 0;

        var updated = _winDriver.UpdateDevModeBytes(ricoh.WindowsName, caps.DefaultDevModeBytes, new DevModeOverrides
        {
            PaperCode = paperCode,
            TrayCode = trayCode > 0 ? trayCode : null,
            Duplex = 0,
            Color = 0,
            Copies = 3,
            Collate = true,
            Staple = 1,
            Orientation = "landscape",
            Scale = 100
        });

        Assert.NotNull(updated);
        var parsed = WinDriverService.ParseDevModeBytes(updated, caps);
        Assert.Equal(paperCode, parsed.PaperCode);
        if (trayCode > 0) Assert.Equal(trayCode, parsed.TrayCode);
        Assert.Equal(0, parsed.Duplex);
        Assert.Equal(0, parsed.Color);
        Assert.Equal(3, parsed.Copies);
        Assert.True(parsed.Collate);
        Assert.Equal("landscape", parsed.Orientation);
        Assert.Equal(100, parsed.Scale);
        Assert.Equal(1, WinDriverService.ReadStapleFromDevMode(ricoh.WindowsName, updated));

        // Now verify switching back to Staple = 0 clears staple cleanly
        var cleared = _winDriver.UpdateDevModeBytes(ricoh.WindowsName, updated, new DevModeOverrides { Staple = 0 });
        Assert.NotNull(cleared);
        Assert.Equal(0, WinDriverService.ReadStapleFromDevMode(ricoh.WindowsName, cleared));
    }

    [Fact]
    public void Database_MigratesLegacySumatraEngineOnce()
    {
        var dbPath = Path.Combine(_tempDir, "mig_test.db");
        var db = new QuanLyInAn.Core.Data.DatabaseService(dbPath);
        db.Initialize();
        var repo = new QuanLyInAn.Core.Data.Repository(db);

        // Simulate a legacy DB that had print_engine = 'sumatra' without the v3.1.3 migration flag
        using (var conn = db.CreateConnection())
        {
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "UPDATE settings SET value = 'sumatra' WHERE key = 'print_engine'; DELETE FROM settings WHERE key = 'migrated_gdi_engine_v313';";
            cmd.ExecuteNonQuery();
        }

        db.Initialize();
        Assert.Equal("gdi", repo.GetSetting("print_engine", ""));

        // Subsequent explicit switch back to 'sumatra' must stick
        repo.SetSetting("print_engine", "sumatra");
        db.Initialize();
        Assert.Equal("sumatra", repo.GetSetting("print_engine", ""));
    }

    [Fact]
    public void ParseDevModeBytes_SimplexOnlyPrinter_ReturnsDuplexZero()
    {
        var printers = _winDriver.ListWindowsPrinters(forceRefresh: true);
        var pdfPrinter = printers.FirstOrDefault(p => p.WindowsName.Contains("Microsoft Print to PDF", StringComparison.OrdinalIgnoreCase));
        if (pdfPrinter == null) return;

        var caps = _winDriver.GetPrinterCapabilities(pdfPrinter.WindowsName, forceRefresh: true);
        Assert.False(caps.DuplexSupported);
        Assert.NotNull(caps.DefaultDevModeBytes);

        var parsed = WinDriverService.ParseDevModeBytes(caps.DefaultDevModeBytes, caps);
        Assert.Equal(0, parsed.Duplex);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
