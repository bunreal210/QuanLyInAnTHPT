using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class PricingService
{
    private readonly Repository _repo;

    public PricingService(Repository repo)
    {
        _repo = repo;
    }

    public CostCalculationResult CalculatePrintCost(
        int pagesCount,
        int copies = 1,
        long? printerId = null,
        string paper = "A4",
        int duplex = 1,
        int color = 0,
        bool isBooklet = false,
        int nup = 1,
        int coverMode = 0,
        int coverDuplex = 0,
        string? mediaType = null)
    {
        if (pagesCount <= 0) pagesCount = 1;
        if (copies <= 0) copies = 1;

        string normPaper = TextHelper.NormalizePaperName(paper);
        string unitType = _repo.GetSetting("pricing_unit", "sheet");

        var bd = PaperBreakdownHelper.CalculateBreakdown(
            pagesCount: pagesCount,
            copies: copies,
            paper: normPaper,
            duplex: duplex,
            isBooklet: isBooklet,
            nup: nup,
            coverMode: coverMode,
            coverDuplex: coverDuplex,
            mediaType: mediaType);

        int duplexForPrice = (isBooklet || duplex == 3 || duplex is 1 or 2) ? 1 : 0;

        int totalPages = pagesCount * copies;
        double unitPrice = _repo.GetUnitPrice(printerId, normPaper, color, duplexForPrice, unitType);
        double amount = unitType == "page" ? bd.TotalSides * unitPrice : bd.TotalSheets * unitPrice;

        return new CostCalculationResult
        {
            PagesPerCopy = pagesCount,
            Copies = copies,
            SheetsPerCopy = bd.SheetsPerCopy,
            SidesPerCopy = bd.SidesPerCopy,
            TotalSheets = bd.TotalSheets,
            TotalSides = bd.TotalSides,
            TotalPages = totalPages,
            SheetsA3 = bd.SheetsA3,
            SheetsA4Regular = bd.SheetsA4Regular,
            SheetsA4Cover = bd.SheetsA4Cover,
            SheetsOther = bd.SheetsOther,
            UnitPrice = unitPrice,
            Amount = amount,
            UnitType = unitType,
            Paper = normPaper
        };
    }
}
