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

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
