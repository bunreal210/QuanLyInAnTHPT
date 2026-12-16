using System.Collections.Concurrent;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using PDFtoImage;
using QuanLyInAn.Core.Helpers;

namespace QuanLyInAn.Core.Services;

public sealed class PdfProcessingService
{
    private static readonly Dictionary<string, (double W, double H)> PaperDimensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ["A4"] = (595.0, 842.0),
        ["A3"] = (842.0, 1191.0),
        ["A5"] = (420.0, 595.0),
        ["LETTER"] = (612.0, 792.0),
        ["LEGAL"] = (612.0, 1008.0),
        ["B4"] = (729.0, 1032.0),
        ["B5"] = (516.0, 729.0)
    };

    private readonly ConcurrentDictionary<string, byte[]> _previewCache = new();
    private readonly LinkedList<string> _cacheOrder = new();
    private readonly object _cacheLock = new();
    private const int MaxCachedPages = 60;

    public static (double W, double H) ResolveTargetDimensions(string targetPaper = "A4")
    {
        string key = TextHelper.NormalizePaperName(targetPaper).ToUpperInvariant();
        return PaperDimensions.TryGetValue(key, out var dims) ? dims : (595.0, 842.0);
    }

    public int GetPageCount(string pdfPath)
    {
        if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            return 0;

        try
        {
            using var doc = PdfReader.Open(pdfPath, PdfDocumentOpenMode.Import);
            return doc.PageCount;
        }
        catch
        {
            try
            {
                return Conversion.GetPageCount(pdfPath);
            }
            catch
            {
                return 0;
            }
        }
    }

    public string DetectPdfPaperSize(string pdfPath)
    {
        if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            return "A4";

        try
        {
            using var doc = PdfReader.Open(pdfPath, PdfDocumentOpenMode.Import);
            if (doc.PageCount == 0)
                return "A4";

            var page = doc.Pages[0];
            double w = Math.Min(page.Width.Point, page.Height.Point);
            double h = Math.Max(page.Width.Point, page.Height.Point);

            if (w is >= 575 and <= 615 && h is >= 820 and <= 860) return "A4";
            if (w is >= 820 and <= 860 && h is >= 1170 and <= 1210) return "A3";
            if (w is >= 405 and <= 435 && h is >= 575 and <= 615) return "A5";
            if (w is >= 595 and <= 625 && h is >= 775 and <= 810) return "Letter";
            if (w is >= 710 and <= 745 && h is >= 1015 and <= 1050) return "B4";
            if (w is >= 500 and <= 530 && h is >= 710 and <= 745) return "B5";
            return $"{(int)w}x{(int)h}";
        }
        catch
        {
            return "A4";
        }
    }

    public byte[] RenderPageToPngBytes(string pdfPath, int pageIndex0Based, int dpi = 130)
    {
        if (!File.Exists(pdfPath))
            throw new FileNotFoundException("Không tìm thấy file PDF để xem trước.", pdfPath);

        var fi = new FileInfo(pdfPath);
        string key = $"{pdfPath}|{fi.LastWriteTimeUtc.Ticks}|{pageIndex0Based}|{dpi}";
        if (_previewCache.TryGetValue(key, out byte[]? cached))
            return cached;

        using var ms = new MemoryStream();
        var opts = new RenderOptions { Dpi = dpi, WithAspectRatio = true, AntiAliasing = PdfAntiAliasing.All };
        Conversion.SavePng(ms, pdfPath, pageIndex0Based, options: opts);
        byte[] bytes = ms.ToArray();

        lock (_cacheLock)
        {
            if (_previewCache.TryAdd(key, bytes))
            {
                _cacheOrder.AddLast(key);
                while (_cacheOrder.Count > MaxCachedPages && _cacheOrder.First != null)
                {
                    string oldest = _cacheOrder.First.Value;
                    _cacheOrder.RemoveFirst();
                    _previewCache.TryRemove(oldest, out _);
                }
            }
        }

        return bytes;
    }

    public string ScalePdfToTargetPaper(
        string inputPdfPath,
        string outputPdfPath,
        string targetPaper = "A4",
        string orientation = "auto")
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        var (targetW, targetH) = ResolveTargetDimensions(targetPaper);

        using var form = XPdfForm.FromFile(inputPdfPath);
        if (form.PageCount == 0)
            throw new InvalidOperationException("File PDF không có trang nào!");

        using var outDoc = new PdfDocument();
        for (int i = 1; i <= form.PageCount; i++)
        {
            form.PageNumber = i;
            bool isLandscape = orientation switch
            {
                "landscape" => true,
                "portrait" => false,
                _ => form.PointWidth > form.PointHeight
            };

            double w = isLandscape ? targetH : targetW;
            double h = isLandscape ? targetW : targetH;

            var page = outDoc.AddPage();
            page.Width = XUnit.FromPoint(w);
            page.Height = XUnit.FromPoint(h);

            using var gfx = XGraphics.FromPdfPage(page);
            DrawFormFit(gfx, form, new XRect(0, 0, w, h));
        }

        EnsureParentDir(outputPdfPath);
        outDoc.Save(outputPdfPath);
        return outputPdfPath;
    }

    public string Create2UpPdf(string inputPdfPath, string outputPdfPath, string targetPaper = "A4")
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        using var form = XPdfForm.FromFile(inputPdfPath);
        int srcCount = form.PageCount;
        if (srcCount == 0)
            throw new InvalidOperationException("File PDF không có trang nào!");

        var (baseW, baseH) = ResolveTargetDimensions(targetPaper);
        double sheetW = baseH;
        double sheetH = baseW;
        double halfW = sheetW / 2.0;
        const double margin = 8.0;

        var rectLeft = new XRect(margin, margin, halfW - 2 * margin, sheetH - 2 * margin);
        var rectRight = new XRect(halfW + margin, margin, halfW - 2 * margin, sheetH - 2 * margin);

        using var outDoc = new PdfDocument();
        int totalSheets = (int)Math.Ceiling(srcCount / 2.0);
        var guidePen = new XPen(XColor.FromArgb(215, 215, 215), 0.5);

        for (int s = 0; s < totalSheets; s++)
        {
            var page = outDoc.AddPage();
            page.Width = XUnit.FromPoint(sheetW);
            page.Height = XUnit.FromPoint(sheetH);

            using var gfx = XGraphics.FromPdfPage(page);
            int p1 = s * 2 + 1;
            int p2 = s * 2 + 2;

            if (p1 <= srcCount)
            {
                form.PageNumber = p1;
                DrawFormFit(gfx, form, rectLeft);
            }
            if (p2 <= srcCount)
            {
                form.PageNumber = p2;
                DrawFormFit(gfx, form, rectRight);
            }

            gfx.DrawLine(guidePen, halfW, margin, halfW, sheetH - margin);
        }

        EnsureParentDir(outputPdfPath);
        outDoc.Save(outputPdfPath);
        return outputPdfPath;
    }

    public string CreateBookletPdf(string inputPdfPath, string outputPdfPath, string targetPaper = "A4")
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        using var form = XPdfForm.FromFile(inputPdfPath);
        int srcCount = form.PageCount;
        if (srcCount == 0)
            throw new InvalidOperationException("File PDF không có trang nào!");

        int totalPages = (int)Math.Ceiling(srcCount / 4.0) * 4;
        var (baseW, baseH) = ResolveTargetDimensions(targetPaper);
        double sheetW = baseH;
        double sheetH = baseW;
        double halfW = sheetW / 2.0;

        var rectLeft = new XRect(0, 0, halfW, sheetH);
        var rectRight = new XRect(halfW, 0, halfW, sheetH);
        var guidePen = new XPen(XColor.FromArgb(215, 215, 215), 0.5);

        using var outDoc = new PdfDocument();
        int sheetsCount = totalPages / 4;

        for (int sheetIdx = 0; sheetIdx < sheetsCount; sheetIdx++)
        {
            int frontLeft = totalPages - (2 * sheetIdx);
            int frontRight = (2 * sheetIdx) + 1;

            var frontPage = outDoc.AddPage();
            frontPage.Width = XUnit.FromPoint(sheetW);
            frontPage.Height = XUnit.FromPoint(sheetH);
            using (var gfx = XGraphics.FromPdfPage(frontPage))
            {
                PlaceSubpage(gfx, form, frontLeft, srcCount, rectLeft);
                PlaceSubpage(gfx, form, frontRight, srcCount, rectRight);
                gfx.DrawLine(guidePen, halfW, 0, halfW, sheetH);
            }

            int backLeft = (2 * sheetIdx) + 2;
            int backRight = totalPages - (2 * sheetIdx) - 1;

            var backPage = outDoc.AddPage();
            backPage.Width = XUnit.FromPoint(sheetW);
            backPage.Height = XUnit.FromPoint(sheetH);
            using (var gfx = XGraphics.FromPdfPage(backPage))
            {
                PlaceSubpage(gfx, form, backLeft, srcCount, rectLeft);
                PlaceSubpage(gfx, form, backRight, srcCount, rectRight);
                gfx.DrawLine(guidePen, halfW, 0, halfW, sheetH);
            }
        }

        EnsureParentDir(outputPdfPath);
        outDoc.Save(outputPdfPath);
        return outputPdfPath;
    }

    public (string? CoverPdfPath, string? BodyPdfPath) SplitCoverAndBodyPdf(
        string inputPdfPath,
        string coverPdfPath,
        string bodyPdfPath,
        int coverMode = 1)
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        using var srcDoc = PdfReader.Open(inputPdfPath, PdfDocumentOpenMode.Import);
        int totalPages = srcDoc.PageCount;
        if (totalPages == 0)
            return (null, null);

        EnsureParentDir(coverPdfPath);
        EnsureParentDir(bodyPdfPath);

        if (totalPages == 1)
        {
            using var single = new PdfDocument();
            single.AddPage(srcDoc.Pages[0]);
            single.Save(coverPdfPath);
            return (coverPdfPath, null);
        }

        if (coverMode == 1)
        {
            using (var coverDoc = new PdfDocument())
            {
                coverDoc.AddPage(srcDoc.Pages[0]);
                coverDoc.Save(coverPdfPath);
            }
            using (var bodyDoc = new PdfDocument())
            {
                for (int i = 1; i < totalPages; i++)
                    bodyDoc.AddPage(srcDoc.Pages[i]);
                bodyDoc.Save(bodyPdfPath);
            }
            return (coverPdfPath, bodyPdfPath);
        }

        if (coverMode == 2)
        {
            using (var coverDoc = new PdfDocument())
            {
                coverDoc.AddPage(srcDoc.Pages[0]);
                coverDoc.AddPage(srcDoc.Pages[totalPages - 1]);
                coverDoc.Save(coverPdfPath);
            }

            if (totalPages > 2)
            {
                using var bodyDoc = new PdfDocument();
                for (int i = 1; i < totalPages - 1; i++)
                    bodyDoc.AddPage(srcDoc.Pages[i]);
                bodyDoc.Save(bodyPdfPath);
                return (coverPdfPath, bodyPdfPath);
            }

            return (coverPdfPath, null);
        }

        return (null, inputPdfPath);
    }

    private static void PlaceSubpage(XGraphics gfx, XPdfForm form, int pageNum1Based, int maxPages, XRect targetRect)
    {
        if (pageNum1Based >= 1 && pageNum1Based <= maxPages)
        {
            form.PageNumber = pageNum1Based;
            DrawFormFit(gfx, form, targetRect);
        }
    }

    private static void DrawFormFit(XGraphics gfx, XPdfForm form, XRect targetRect)
    {
        double srcW = form.PointWidth > 0 ? form.PointWidth : 595.0;
        double srcH = form.PointHeight > 0 ? form.PointHeight : 842.0;

        double scale = Math.Min(targetRect.Width / srcW, targetRect.Height / srcH);
        double drawW = srcW * scale;
        double drawH = srcH * scale;
        double offsetX = targetRect.X + (targetRect.Width - drawW) / 2.0;
        double offsetY = targetRect.Y + (targetRect.Height - drawH) / 2.0;

        gfx.DrawImage(form, offsetX, offsetY, drawW, drawH);
    }

    private static void EnsureParentDir(string path)
    {
        string? parent = Path.GetDirectoryName(Path.GetFullPath(path));
        if (!string.IsNullOrEmpty(parent))
            Directory.CreateDirectory(parent);
    }
}
