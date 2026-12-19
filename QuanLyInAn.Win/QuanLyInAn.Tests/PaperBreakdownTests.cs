using Dapper;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class PaperBreakdownTests : IDisposable
{
    private readonly string _tempDir;
    private readonly DatabaseService _db;
    private readonly Repository _repo;
    private readonly PricingService _pricing;
    private readonly ReportService _reports;

    public PaperBreakdownTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_paper_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        _db = new DatabaseService(Path.Combine(_tempDir, "test.db"));
        _db.Initialize();
        _repo = new Repository(_db);
        _pricing = new PricingService(_repo);
        _reports = new ReportService(_db);
    }

    [Fact]
    public void CalculateBreakdown_And_Pricing_HandlesAllPaperModes()
    {
        var a3 = _pricing.CalculatePrintCost(pagesCount: 5, copies: 10, paper: "A3 (297 x 420 mm)", duplex: 1, color: 0);
        Assert.Equal((30, 0, 0, 30), (a3.SheetsA3, a3.SheetsA4Regular, a3.SheetsA4Cover, a3.TotalSheets));

        var a4Reg = _pricing.CalculatePrintCost(pagesCount: 10, copies: 4, paper: "A4", duplex: 1, color: 0, coverMode: 0);
        Assert.Equal((0, 20, 0, 20), (a4Reg.SheetsA3, a4Reg.SheetsA4Regular, a4Reg.SheetsA4Cover, a4Reg.TotalSheets));

        // Cover front (1 sheet) + remaining 10 pages duplex (5 sheets) = 6 sheets/copy
        var a4Cov1 = _pricing.CalculatePrintCost(pagesCount: 11, copies: 10, paper: "A4", duplex: 1, color: 0, coverMode: 1);
        Assert.Equal((0, 50, 10, 60), (a4Cov1.SheetsA3, a4Cov1.SheetsA4Regular, a4Cov1.SheetsA4Cover, a4Cov1.TotalSheets));

        // Front & back cover (2 sheets) + remaining 8 pages duplex (4 sheets) = 6 sheets/copy
        var a4Cov2 = _pricing.CalculatePrintCost(pagesCount: 10, copies: 5, paper: "A4", duplex: 1, color: 0, coverMode: 2);
        Assert.Equal((0, 20, 10, 30), (a4Cov2.SheetsA3, a4Cov2.SheetsA4Regular, a4Cov2.SheetsA4Cover, a4Cov2.TotalSheets));

        // Entire document on cover stock
        var a4Cov3 = _pricing.CalculatePrintCost(pagesCount: 4, copies: 7, paper: "A4", duplex: 1, color: 0, coverMode: 3);
        Assert.Equal((0, 0, 14, 14), (a4Cov3.SheetsA3, a4Cov3.SheetsA4Regular, a4Cov3.SheetsA4Cover, a4Cov3.TotalSheets));

        // Back cover only
        var a4Cov4 = _pricing.CalculatePrintCost(pagesCount: 5, copies: 2, paper: "A4", duplex: 1, color: 0, coverMode: 4);
        Assert.Equal((0, 4, 2, 6), (a4Cov4.SheetsA3, a4Cov4.SheetsA4Regular, a4Cov4.SheetsA4Cover, a4Cov4.TotalSheets));

        // Media type keyword detection
        Assert.True(PaperBreakdownHelper.IsCoverMediaType("Thick Paper"));
        Assert.True(PaperBreakdownHelper.IsCoverMediaType("Giấy bìa cứng 180gsm"));
        Assert.False(PaperBreakdownHelper.IsCoverMediaType("Plain Paper"));
        Assert.False(PaperBreakdownHelper.IsCoverMediaType("Mặc định Driver"));

        var a4Thick = _pricing.CalculatePrintCost(pagesCount: 2, copies: 10, paper: "A4", duplex: 0, color: 0, coverMode: 0, mediaType: "Thick Paper");
        Assert.Equal((0, 0, 20), (a4Thick.SheetsA3, a4Thick.SheetsA4Regular, a4Thick.SheetsA4Cover));

        // A5 falls under SheetsOther
        var a5 = PaperBreakdownHelper.CalculateBreakdown(pagesCount: 4, copies: 2, paper: "A5", duplex: 1);
        Assert.Equal((0, 0, 0, 4), (a5.SheetsA3, a5.SheetsA4Regular, a5.SheetsA4Cover, a5.SheetsOther));
    }

    [Fact]
    public void DatabaseBackfill_And_Reports_And_HistorySummary_WorkAccurately()
    {
        var gv = _repo.UpsertRequester(new Requester { Name = "Cô Hoa", Type = "teacher", Department = "Sử" }, emitSyncEvent: false);

        using (var conn = _db.CreateConnection())
        {
            conn.Execute("""
                INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status)
                VALUES (@rid, 'Legacy A3', 'pdf', 4, 5, 10, 'A3', 1, 0, '', 7000, 'printed');
                INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status)
                VALUES (@rid, 'Legacy Cover', 'pdf', 11, 4, 24, 'A4', 1, 1, '', 8400, 'printed');
                INSERT INTO print_jobs (requester_id, title, file_type, pages, copies, sheets, paper, duplex, cover_mode, media_type, amount, status)
                VALUES (@rid, 'Cancelled A3', 'pdf', 4, 5, 10, 'A3', 1, 0, '', 7000, 'cancelled');
                """, new { rid = gv.Id });
        }

        // Re-running Initialize triggers idempotent backfill
        _db.Initialize();
        _db.Initialize();

        var summary = _repo.GetPrintJobsSummary(timeFilter: "all");
        Assert.Equal(2, summary.ValidJobs);
        Assert.Equal(10, summary.TotalSheetsA3);
        Assert.Equal(20, summary.TotalSheetsA4Regular);
        Assert.Equal(4, summary.TotalSheetsA4Cover);
        Assert.Equal(34, summary.TotalSheets);

        var dash = _reports.GetDashboardSummary();
        Assert.Equal(10, dash.TodaySheetsA3);
        Assert.Equal(20, dash.TodaySheetsA4Regular);
        Assert.Equal(4, dash.TodaySheetsA4Cover);
        Assert.Equal(34, dash.TodaySheets);

        var reportRow = _reports.GetReportByRequesters("all").Single(r => r.Id == gv.Id);
        Assert.Equal((10, 20, 4, 34), (reportRow.TotalSheetsA3, reportRow.TotalSheetsA4Regular, reportRow.TotalSheetsA4Cover, reportRow.TotalSheets));
    }

    [Fact]
    public void DeltaSync_And_ReceiptPdf_PreservePaperBreakdown()
    {
        string cloudDir = Path.Combine(_tempDir, "cloud");
        Directory.CreateDirectory(cloudDir);

        var sync = new DeltaSyncService(_db, _repo);
        sync.PublishEvent(new SyncEvent
        {
            EventType = "job.upsert",
            SourceMachine = "OTHER-PC",
            Job = new PrintJobSyncDto
            {
                SyncUuid = "legacy-uuid-1",
                CreatedAt = "2026-12-19 08:00:00",
                RequesterName = "Thầy Nam Sync",
                RequesterType = "teacher",
                Title = "Đề Đồng Bộ Cũ",
                FileType = "pdf",
                Pages = 11,
                Copies = 2,
                Sheets = 12,
                Paper = "A4",
                Duplex = 1,
                CoverMode = 1,
                Amount = 4200,
                Status = "printed"
            }
        }, cloudDir);

        // Create second DB to simulate another machine importing the event
        var db2 = new DatabaseService(Path.Combine(_tempDir, "test2.db"));
        db2.Initialize();
        var repo2 = new Repository(db2);
        using var sync2 = new DeltaSyncService(db2, repo2);
        var (ok, applied, _) = sync2.SyncNow(cloudDir);
        Assert.True(ok);
        Assert.Equal(1, applied);

        var imported = repo2.GetPrintJobs(timeFilter: "all").Single();
        Assert.Equal((0, 10, 2), (imported.SheetsA3, imported.SheetsA4Regular, imported.SheetsA4Cover));

        string pdfPath = Path.Combine(_tempDir, "Receipt_Breakdown.pdf");
        new ReceiptService().GenerateReceiptPdf("Thầy Nam Sync", "teacher", "Toán", [imported], pdfPath);
        Assert.True(File.Exists(pdfPath));
        Assert.True(new FileInfo(pdfPath).Length > 1000);
        sync.Dispose();
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
