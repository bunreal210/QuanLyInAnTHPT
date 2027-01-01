using System.Collections.Concurrent;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using PDFtoImage;
using QuanLyInAn.Core.Helpers;
using SkiaSharp;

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
                using var stream = File.OpenRead(pdfPath);
                return Conversion.GetPageCount(stream);
            }
            catch
            {
                return 0;
            }
        }
    }

    public (double WidthPt, double HeightPt) GetPageSizePoints(string pdfPath, int pageIndex0Based = 0)
    {
        if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            return (595.0, 842.0);

        try
        {
            using var doc = PdfReader.Open(pdfPath, PdfDocumentOpenMode.Import);
            if (doc.PageCount == 0)
                return (595.0, 842.0);
            int idx = Math.Clamp(pageIndex0Based, 0, doc.PageCount - 1);
            var page = doc.Pages[idx];
            double w = page.Width.Point;
            double h = page.Height.Point;
            int rot = ((page.Rotate % 360) + 360) % 360;
            return rot is 90 or 270 ? (h, w) : (w, h);
        }
        catch
        {
            return (595.0, 842.0);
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

    public static (List<int> Pages1Based, string? Error) ParsePageRangesStrict(string? rangeText, int totalPages)
    {
        if (totalPages <= 0) totalPages = 1;
        string raw = (rangeText ?? string.Empty).Trim();
        if (string.IsNullOrEmpty(raw))
            return (Enumerable.Range(1, totalPages).ToList(), null);

        var selected = new SortedSet<int>();
        foreach (string partRaw in raw.Split(',', StringSplitOptions.TrimEntries))
        {
            if (string.IsNullOrEmpty(partRaw))
                return ([], "Khoảng trang có dấu phẩy dư thừa.");

            if (partRaw.Contains('-'))
            {
                string[] bounds = partRaw.Split('-');
                if (bounds.Length != 2 ||
                    !int.TryParse(bounds[0].Trim(), out int start) ||
                    !int.TryParse(bounds[1].Trim(), out int end))
                {
                    return ([], $"Cú pháp khoảng trang không hợp lệ: '{partRaw}'. Ví dụ đúng: 1-3, 5");
                }
                if (start < 1 || end > totalPages || start > end)
                    return ([], $"Khoảng trang '{partRaw}' vượt ngoài phạm vi 1..{totalPages}.");

                for (int p = start; p <= end; p++)
                    selected.Add(p);
            }
            else
            {
                if (!int.TryParse(partRaw, out int p))
                    return ([], $"Số trang không hợp lệ: '{partRaw}'.");
                if (p < 1 || p > totalPages)
                    return ([], $"Trang {p} vượt ngoài tổng số {totalPages} trang.");
                selected.Add(p);
            }
        }

        if (selected.Count == 0)
            return ([], "Không có trang nào được chọn.");

        return (selected.ToList(), null);
    }

    public string ExtractPagesToNewPdf(string inputPdfPath, string outputPdfPath, IReadOnlyList<int> pages1Based)
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        using var srcDoc = PdfReader.Open(inputPdfPath, PdfDocumentOpenMode.Import);
        using var outDoc = new PdfDocument();
        foreach (int p in pages1Based)
        {
            if (p >= 1 && p <= srcDoc.PageCount)
                outDoc.AddPage(srcDoc.Pages[p - 1]);
        }

        EnsureParentDir(outputPdfPath);
        outDoc.Save(outputPdfPath);
        return outputPdfPath;
    }

    public byte[] RenderPageToPngBytes(string pdfPath, int pageIndex0Based, int dpi = 130)
    {
        if (!File.Exists(pdfPath))
            throw new FileNotFoundException("Không tìm thấy file PDF để xem trước.", pdfPath);

        var fi = new FileInfo(pdfPath);
        string key = $"{pdfPath}|{fi.LastWriteTimeUtc.Ticks}|{pageIndex0Based}|{dpi}";
        if (_previewCache.TryGetValue(key, out byte[]? cached))
            return cached;

        using var pdfStream = File.OpenRead(pdfPath);
        using var ms = new MemoryStream();
        var opts = new RenderOptions
        {
            Dpi = dpi,
            WithAspectRatio = true,
            AntiAliasing = PdfAntiAliasing.All,
            BackgroundColor = SKColors.White
        };
        Conversion.SavePng(ms, pdfStream, page: pageIndex0Based, leaveOpen: false, options: opts);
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

    public (int Width, int Height, byte[] Bgr24Bytes) RenderPageToBgr24(
        string pdfPath,
        int pageIndex0Based,
        int dpi,
        bool rotate90)
    {
        using var pdfStream = File.OpenRead(pdfPath);
        var opts = new RenderOptions
        {
            Dpi = Math.Clamp(dpi, 72, 600),
            WithAspectRatio = true,
            AntiAliasing = PdfAntiAliasing.All,
            Rotation = rotate90 ? PdfRotation.Rotate90 : PdfRotation.Rotate0,
            BackgroundColor = SKColors.White
        };

        using SKBitmap bmp = Conversion.ToImage(pdfStream, page: pageIndex0Based, leaveOpen: false, options: opts);
        int w = bmp.Width;
        int h = bmp.Height;
        int stride = ((w * 3 + 3) / 4) * 4;
        byte[] bgr = new byte[stride * h];

        using SKBitmap? ownedCopy = bmp.ColorType == SKColorType.Bgra8888
            ? null
            : bmp.Copy(SKColorType.Bgra8888);
        SKBitmap bgraBmp = ownedCopy ?? bmp;

        ReadOnlySpan<byte> src = bgraBmp.GetPixelSpan();
        int srcRowBytes = w * 4;
        for (int y = 0; y < h; y++)
        {
            int srcOffset = y * srcRowBytes;
            int dstOffset = y * stride;
            for (int x = 0; x < w; x++)
            {
                int si = srcOffset + x * 4;
                int di = dstOffset + x * 3;
                byte a = src[si + 3];
                if (a == 255)
                {
                    bgr[di] = src[si];         // B
                    bgr[di + 1] = src[si + 1]; // G
                    bgr[di + 2] = src[si + 2]; // R
                }
                else if (a == 0)
                {
                    bgr[di] = 255;
                    bgr[di + 1] = 255;
                    bgr[di + 2] = 255;
                }
                else
                {
                    int inv = 255 - a;
                    bgr[di] = (byte)((src[si] * a + 255 * inv) / 255);
                    bgr[di + 1] = (byte)((src[si + 1] * a + 255 * inv) / 255);
                    bgr[di + 2] = (byte)((src[si + 2] * a + 255 * inv) / 255);
                }
            }
        }

        return (w, h, bgr);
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

    /// <summary>
    /// Splits a PDF into front cover, body, and back cover parts based on cover position and cover duplex (1-sided = 1 page per cover, 2-sided = 2 pages per cover).
    /// </summary>
    public (string? FrontCoverPdf, string? BodyPdf, string? BackCoverPdf) SplitCoverPartsPdf(
        string inputPdfPath,
        string tempDir,
        string stamp,
        int coverMode,
        int coverDuplex = 0)
    {
        if (!File.Exists(inputPdfPath))
            throw new FileNotFoundException($"Không tìm thấy file PDF: {inputPdfPath}");

        if (coverMode is not (1 or 2 or 4))
            return (null, inputPdfPath, null);

        using var srcDoc = PdfReader.Open(inputPdfPath, PdfDocumentOpenMode.Import);
        int totalPages = srcDoc.PageCount;
        if (totalPages == 0)
            return (null, null, null);

        Directory.CreateDirectory(tempDir);

        string SaveSlice(int startIdx, int count, string suffix)
        {
            string outPath = Path.Combine(tempDir, $"{suffix}_{stamp}.pdf");
            using var outDoc = new PdfDocument();
            for (int i = 0; i < count; i++)
                outDoc.AddPage(srcDoc.Pages[startIdx + i]);
            outDoc.Save(outPath);
            return outPath;
        }

        int coverPages = coverDuplex == 0 ? 1 : 2;

        if (coverMode == 1) // Chi bia truoc
        {
            int frontCount = Math.Min(coverPages, totalPages);
            string frontPdf = SaveSlice(0, frontCount, "cover_front");
            string? bodyPdf = totalPages > frontCount ? SaveSlice(frontCount, totalPages - frontCount, "body") : null;
            return (frontPdf, bodyPdf, null);
        }

        if (coverMode == 4) // Chi bia sau
        {
            int backCount = Math.Min(coverPages, totalPages);
            int backStart = totalPages - backCount;
            string? bodyPdf = backStart > 0 ? SaveSlice(0, backStart, "body") : null;
            string backPdf = SaveSlice(backStart, backCount, "cover_back");
            return (null, bodyPdf, backPdf);
        }

        // coverMode == 2: Ca bia truoc & bia sau
        if (totalPages <= coverPages)
            return (SaveSlice(0, totalPages, "cover_front"), null, null);

        if (totalPages <= coverPages * 2)
        {
            string frontPdf = SaveSlice(0, coverPages, "cover_front");
            string backPdf = SaveSlice(coverPages, totalPages - coverPages, "cover_back");
            return (frontPdf, null, backPdf);
        }

        string fPdf = SaveSlice(0, coverPages, "cover_front");
        string bPdf = SaveSlice(coverPages, totalPages - coverPages * 2, "body");
        string bkPdf = SaveSlice(totalPages - coverPages, coverPages, "cover_back");
        return (fPdf, bPdf, bkPdf);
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
