using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Helpers;

public sealed record PaperBreakdownResult(
    string Paper,
    int SheetsPerCopy,
    int SidesPerCopy,
    int CoverSheetsPerCopy,
    int BodySheetsPerCopy,
    int TotalSheets,
    int TotalSides,
    int SheetsA3,
    int SheetsA4Regular,
    int SheetsA4Cover,
    int SheetsOther);

public static class PaperBreakdownHelper
{
    public static bool IsCoverMediaType(string? mediaType)
    {
        if (string.IsNullOrWhiteSpace(mediaType))
            return false;

        string clean = TextHelper.RemoveAccents(mediaType);
        if (string.IsNullOrEmpty(clean) || clean is "0" or "none" or "auto")
            return false;

        if (clean.Contains("mac dinh", StringComparison.Ordinal) ||
            clean.Contains("plain", StringComparison.Ordinal) ||
            clean.Contains("normal", StringComparison.Ordinal) ||
            clean.Contains("thin", StringComparison.Ordinal))
        {
            return false;
        }

        string[] keywords = ["bia", "cover", "thick", "card", "heavy", "giay day"];
        return keywords.Any(kw => clean.Contains(kw, StringComparison.Ordinal));
    }

    public static PaperBreakdownResult CalculateBreakdown(
        int pagesCount,
        int copies = 1,
        string paper = "A4",
        int duplex = 1,
        bool isBooklet = false,
        int nup = 1,
        int coverMode = 0,
        int coverDuplex = 0,
        string? mediaType = null)
    {
        if (pagesCount <= 0) pagesCount = 1;
        if (copies <= 0) copies = 1;
        if (nup <= 0) nup = 1;

        string normPaper = TextHelper.NormalizePaperName(paper);
        bool allCoverByMedia = coverMode == 0 && IsCoverMediaType(mediaType);
        bool isDuplex = duplex is 1 or 2;
        int coverPagesPerSheet = coverDuplex == 0 ? 1 : 2;

        int coverSheetsPerCopy;
        int bodySheetsPerCopy;
        int sidesPerCopy;

        if (isBooklet || duplex == 3)
        {
            int totalPerCopy = (int)Math.Ceiling(pagesCount / 4.0);
            sidesPerCopy = (int)Math.Ceiling(pagesCount / 2.0);
            if (coverMode == 3 || allCoverByMedia)
            {
                coverSheetsPerCopy = totalPerCopy;
                bodySheetsPerCopy = 0;
            }
            else if (coverMode is 1 or 2 or 4)
            {
                coverSheetsPerCopy = 1;
                bodySheetsPerCopy = Math.Max(0, totalPerCopy - 1);
            }
            else
            {
                coverSheetsPerCopy = 0;
                bodySheetsPerCopy = totalPerCopy;
            }
        }
        else if (nup == 2)
        {
            int imposed = (int)Math.Ceiling(pagesCount / 2.0);
            sidesPerCopy = imposed;
            (coverSheetsPerCopy, bodySheetsPerCopy) = SplitSheets(imposed, isDuplex, coverMode, coverDuplex, coverPagesPerSheet, allCoverByMedia);
        }
        else
        {
            sidesPerCopy = pagesCount;
            (coverSheetsPerCopy, bodySheetsPerCopy) = SplitSheets(pagesCount, isDuplex, coverMode, coverDuplex, coverPagesPerSheet, allCoverByMedia);
        }

        int sheetsPerCopy = coverSheetsPerCopy + bodySheetsPerCopy;
        int totalCover = coverSheetsPerCopy * copies;
        int totalBody = bodySheetsPerCopy * copies;
        int totalSheets = totalCover + totalBody;
        int totalSides = sidesPerCopy * copies;

        int sheetsA3 = 0;
        int sheetsA4Regular = 0;
        int sheetsA4Cover = 0;
        int sheetsOther = 0;

        if (string.Equals(normPaper, "A3", StringComparison.OrdinalIgnoreCase))
        {
            sheetsA3 = totalSheets;
        }
        else if (string.Equals(normPaper, "A4", StringComparison.OrdinalIgnoreCase))
        {
            sheetsA4Regular = totalBody;
            sheetsA4Cover = totalCover;
        }
        else
        {
            sheetsOther = totalSheets;
        }

        return new PaperBreakdownResult(
            normPaper,
            sheetsPerCopy,
            sidesPerCopy,
            coverSheetsPerCopy,
            bodySheetsPerCopy,
            totalSheets,
            totalSides,
            sheetsA3,
            sheetsA4Regular,
            sheetsA4Cover,
            sheetsOther);
    }

    private static (int CoverSheets, int BodySheets) SplitSheets(
        int logicalPages,
        bool isDuplex,
        int coverMode,
        int coverDuplex,
        int coverPagesPerSheet,
        bool allCoverByMedia)
    {
        if (coverMode == 3 || allCoverByMedia)
        {
            bool coverIsDuplex = isDuplex || coverDuplex is 1 or 2;
            int cov = coverIsDuplex ? (int)Math.Ceiling(logicalPages / 2.0) : logicalPages;
            return (cov, 0);
        }

        if (coverMode is 1 or 4)
        {
            int rem = Math.Max(0, logicalPages - coverPagesPerSheet);
            int body = isDuplex ? (int)Math.Ceiling(rem / 2.0) : rem;
            return (1, body);
        }

        if (coverMode == 2)
        {
            if (logicalPages <= coverPagesPerSheet)
                return (1, 0);
            if (logicalPages <= coverPagesPerSheet * 2)
                return (2, 0);
            int rem = logicalPages - coverPagesPerSheet * 2;
            int body = isDuplex ? (int)Math.Ceiling(rem / 2.0) : rem;
            return (2, body);
        }

        return (0, isDuplex ? (int)Math.Ceiling(logicalPages / 2.0) : logicalPages);
    }

    public static (int SheetsA3, int SheetsA4Regular, int SheetsA4Cover) ResolveJobPaperBreakdown(PrintJob job) =>
        ResolveJobPaperBreakdown(
            job.SheetsA3, job.SheetsA4Regular, job.SheetsA4Cover,
            job.Sheets, job.Paper, job.Pages, job.Copies,
            job.Duplex, job.LayoutMode, job.CoverMode, job.CoverDuplex, job.MediaType);

    public static (int SheetsA3, int SheetsA4Regular, int SheetsA4Cover) ResolveJobPaperBreakdown(
        int curA3,
        int curA4Regular,
        int curA4Cover,
        int totalSheets,
        string? paper,
        int pages,
        int copies,
        int duplex,
        string? layoutMode,
        int coverMode,
        int coverDuplex,
        string? mediaType)
    {
        int a3 = Math.Max(0, curA3);
        int a4Reg = Math.Max(0, curA4Regular);
        int a4Cov = Math.Max(0, curA4Cover);
        int total = Math.Max(0, totalSheets);

        if (a3 + a4Reg + a4Cov > 0)
            return (a3, a4Reg, a4Cov);

        if (total == 0)
            return (0, 0, 0);

        string normPaper = TextHelper.NormalizePaperName(paper ?? "A4");
        if (string.Equals(normPaper, "A3", StringComparison.OrdinalIgnoreCase))
            return (total, 0, 0);

        if (string.Equals(normPaper, "A4", StringComparison.OrdinalIgnoreCase))
        {
            if (coverMode == 3 || (coverMode == 0 && IsCoverMediaType(mediaType)))
                return (0, 0, total);

            if (coverMode is 1 or 2 or 4)
            {
                string mode = (layoutMode ?? "standard").Trim().ToLowerInvariant();
                bool isBooklet = mode == "booklet" || duplex == 3;
                int nup = mode == "2up" ? 2 : 1;
                var bd = CalculateBreakdown(
                    pagesCount: Math.Max(1, pages),
                    copies: Math.Max(1, copies),
                    paper: normPaper,
                    duplex: duplex,
                    isBooklet: isBooklet,
                    nup: nup,
                    coverMode: coverMode,
                    coverDuplex: coverDuplex,
                    mediaType: mediaType);
                int cov = Math.Min(total, bd.SheetsA4Cover);
                int reg = Math.Max(0, total - cov);
                return (0, reg, cov);
            }

            return (0, total, 0);
        }

        return (0, 0, 0);
    }

    public static string FormatCoverModeVn(int coverMode) => coverMode switch
    {
        1 => "Bìa trước",
        2 => "Bìa trước & sau",
        3 => "Toàn bộ bìa",
        4 => "Bìa sau",
        _ => "Không bìa"
    };

    public static string FormatShortBreakdown(int sheetsA3, int sheetsA4Regular, int sheetsA4Cover, int totalSheets = 0)
    {
        var parts = new List<string>(3);
        if (sheetsA3 > 0) parts.Add($"{sheetsA3:N0} tờ A3");
        if (sheetsA4Cover > 0) parts.Add($"{sheetsA4Cover:N0} tờ A4 bìa");
        if (sheetsA4Regular > 0) parts.Add($"{sheetsA4Regular:N0} tờ A4 thường");
        return parts.Count > 0 ? string.Join(" + ", parts) : $"{Math.Max(0, totalSheets):N0} tờ";
    }
}
