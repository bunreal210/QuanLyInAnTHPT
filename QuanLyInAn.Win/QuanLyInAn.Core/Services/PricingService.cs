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
        int nup = 1)
    {
        if (pagesCount <= 0) pagesCount = 1;
        if (copies <= 0) copies = 1;

        string normPaper = TextHelper.NormalizePaperName(paper);
        string unitType = _repo.GetSetting("pricing_unit", "sheet");

        int sheetsPerCopy;
        int sidesPerCopy;
        int duplexForPrice;

        if (isBooklet || duplex == 3)
        {
            sheetsPerCopy = (int)Math.Ceiling(pagesCount / 4.0);
            sidesPerCopy = (int)Math.Ceiling(pagesCount / 2.0);
            duplexForPrice = 1;
        }
        else if (nup == 2)
        {
            sidesPerCopy = (int)Math.Ceiling(pagesCount / 2.0);
            if (duplex is 1 or 2)
            {
                sheetsPerCopy = (int)Math.Ceiling(pagesCount / 4.0);
                duplexForPrice = 1;
            }
            else
            {
                sheetsPerCopy = (int)Math.Ceiling(pagesCount / 2.0);
                duplexForPrice = 0;
            }
        }
        else if (duplex is 1 or 2)
        {
            sheetsPerCopy = (int)Math.Ceiling(pagesCount / 2.0);
            sidesPerCopy = pagesCount;
            duplexForPrice = 1;
        }
        else
        {
            sheetsPerCopy = pagesCount;
            sidesPerCopy = pagesCount;
            duplexForPrice = 0;
        }

        int totalSheets = sheetsPerCopy * copies;
        int totalSides = sidesPerCopy * copies;
        int totalPages = pagesCount * copies;

        double unitPrice = _repo.GetUnitPrice(printerId, normPaper, color, duplexForPrice, unitType);
        double amount = unitType == "page" ? totalSides * unitPrice : totalSheets * unitPrice;

        return new CostCalculationResult
        {
            PagesPerCopy = pagesCount,
            Copies = copies,
            SheetsPerCopy = sheetsPerCopy,
            SidesPerCopy = sidesPerCopy,
            TotalSheets = totalSheets,
            TotalSides = totalSides,
            TotalPages = totalPages,
            UnitPrice = unitPrice,
            Amount = amount,
            UnitType = unitType,
            Paper = normPaper
        };
    }
}
