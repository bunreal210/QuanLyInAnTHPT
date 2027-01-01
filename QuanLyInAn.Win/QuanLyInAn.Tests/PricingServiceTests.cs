using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class PricingServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly Repository _repo;
    private readonly PricingService _pricing;

    public PricingServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_test_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        var db = new DatabaseService(Path.Combine(_tempDir, "test.db"));
        db.Initialize();
        _repo = new Repository(db);
        _pricing = new PricingService(_repo);
    }

    [Fact]
    public void Calculate_Simplex_Duplex_2Up_Booklet_Correctly()
    {
        // A4 1 mat: 250d/to -> 5 trang * 2 ban = 10 to = 2500d
        var simplex = _pricing.CalculatePrintCost(pagesCount: 5, copies: 2, paper: "A4", duplex: 0, color: 0);
        Assert.Equal(5, simplex.SheetsPerCopy);
        Assert.Equal(10, simplex.TotalSheets);
        Assert.Equal(2500, simplex.Amount);

        // A4 2 mat: 350d/to -> 5 trang = ceil(5/2)=3 to/ban * 2 ban = 6 to = 2100d
        var duplex = _pricing.CalculatePrintCost(pagesCount: 5, copies: 2, paper: "A4", duplex: 1, color: 0);
        Assert.Equal(3, duplex.SheetsPerCopy);
        Assert.Equal(6, duplex.TotalSheets);
        Assert.Equal(2100, duplex.Amount);

        // A4 2-Up 2 mat: 8 trang -> ceil(8/4)=2 to/ban * 3 ban = 6 to
        var twoUp = _pricing.CalculatePrintCost(pagesCount: 8, copies: 3, paper: "A4", duplex: 1, color: 0, nup: 2);
        Assert.Equal(2, twoUp.SheetsPerCopy);
        Assert.Equal(6, twoUp.TotalSheets);
        Assert.Equal(2100, twoUp.Amount);

        // Booklet A3: 700d/to -> 9 trang -> ceil(9/4)=3 to/ban * 10 ban = 30 to = 21000d
        var booklet = _pricing.CalculatePrintCost(pagesCount: 9, copies: 10, paper: "A3", duplex: 3, color: 0, isBooklet: true);
        Assert.Equal(3, booklet.SheetsPerCopy);
        Assert.Equal(30, booklet.TotalSheets);
        Assert.Equal(21000, booklet.Amount);
    }

    [Fact]
    public void Calculate_ByPageUnit_Works()
    {
        _repo.SetSetting("pricing_unit", "page");
        var res = _pricing.CalculatePrintCost(pagesCount: 6, copies: 2, paper: "A4", duplex: 1, color: 0);
        Assert.Equal("page", res.UnitType);
        Assert.Equal(12, res.TotalSides);
        Assert.Equal(12 * 350, res.Amount);
    }

    [Fact]
    public void UpdatePriceRule_UpsertsExistingInsteadOfDuplicating()
    {
        int beforeCount = _repo.GetPriceRules().Count;
        _repo.UpdatePriceRule(new QuanLyInAn.Core.Models.PriceRule
        {
            Paper = "A4",
            Color = 0,
            Duplex = 1,
            PricePerUnit = 400,
            UnitType = "sheet"
        }, emitSyncEvent: false);
        _repo.UpdatePriceRule(new QuanLyInAn.Core.Models.PriceRule
        {
            Paper = "A4",
            Color = 0,
            Duplex = 1,
            PricePerUnit = 450,
            UnitType = "sheet"
        }, emitSyncEvent: false);

        Assert.Equal(beforeCount, _repo.GetPriceRules().Count);
        Assert.Equal(450, _repo.GetUnitPrice(null, "A4", 0, 1, "sheet"));
    }

    [Fact]
    public void GetPrintJobs_SearchesBeyondLimit()
    {
        var req = _repo.GetCachedRequesters().First();
        _repo.InsertPrintJob(new QuanLyInAn.Core.Models.PrintJob
        {
            RequesterId = req.Id,
            Title = "Đề Toán Đặc Biệt Cũ",
            FileType = "pdf",
            Pages = 2,
            Copies = 1,
            Sheets = 1,
            Amount = 350,
            Status = "printed"
        }, emitSyncEvent: false);

        for (int i = 0; i < 5; i++)
        {
            _repo.InsertPrintJob(new QuanLyInAn.Core.Models.PrintJob
            {
                RequesterId = req.Id,
                Title = $"Tài liệu mới {i}",
                FileType = "pdf",
                Pages = 2,
                Copies = 1,
                Sheets = 1,
                Amount = 350,
                Status = "printed"
            }, emitSyncEvent: false);
        }

        // Limit = 2, target job is oldest (#6 from top) -> must still be found!
        var found = _repo.GetPrintJobs(search: "toan dac biet", limit: 2);
        Assert.Single(found);
        Assert.Equal("Đề Toán Đặc Biệt Cũ", found[0].Title);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
