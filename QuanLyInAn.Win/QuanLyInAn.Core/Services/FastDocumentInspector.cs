using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace QuanLyInAn.Core.Services;

public sealed record FastInspectResult(
    int PageCount,
    string PaperSize,
    bool IsExactPageCount,
    bool IsOfficeFile,
    bool NeedsPdfForPreview);

public sealed partial class FastDocumentInspector
{
    private readonly PdfProcessingService _pdfService;

    private static readonly HashSet<string> OfficeExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".doc", ".docx", ".rtf", ".xls", ".xlsx", ".ppt", ".pptx"
    };

    private static readonly HashSet<string> ImageExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff"
    };

    [GeneratedRegex(@"^ppt/slides/slide\d+\.xml$", RegexOptions.IgnoreCase)]
    private static partial Regex PptSlideRegex();

    public FastDocumentInspector(PdfProcessingService pdfService)
    {
        _pdfService = pdfService;
    }

    public static bool IsOfficeFile(string filePath)
        => OfficeExtensions.Contains(Path.GetExtension(filePath));

    public static bool IsImageFile(string filePath)
        => ImageExtensions.Contains(Path.GetExtension(filePath));

    public FastInspectResult InspectFast(string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            return new FastInspectResult(1, "A4", false, false, false);

        string ext = Path.GetExtension(filePath).ToLowerInvariant();

        if (ext == ".pdf")
        {
            int count = Math.Max(1, _pdfService.GetPageCount(filePath));
            string paper = _pdfService.DetectPdfPaperSize(filePath);
            return new FastInspectResult(count, paper, true, false, false);
        }

        if (ImageExtensions.Contains(ext))
        {
            return new FastInspectResult(1, "A4", true, false, false);
        }

        if (ext == ".docx")
        {
            int pages = TryReadDocxPagesFromZip(filePath);
            return new FastInspectResult(pages > 0 ? pages : 1, "A4", false, true, true);
        }

        if (ext == ".pptx")
        {
            int slides = TryCountPptxSlidesFromZip(filePath);
            return new FastInspectResult(slides > 0 ? slides : 1, "A4", slides > 0, true, true);
        }

        if (OfficeExtensions.Contains(ext))
        {
            return new FastInspectResult(1, "A4", false, true, true);
        }

        return new FastInspectResult(1, "A4", false, false, false);
    }

    private static int TryReadDocxPagesFromZip(string docxPath)
    {
        try
        {
            using var fs = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
            var appXml = zip.GetEntry("docProps/app.xml");
            if (appXml == null) return 0;

            using var stream = appXml.Open();
            var doc = XDocument.Load(stream);
            var pagesEl = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "Pages");
            if (pagesEl != null && int.TryParse(pagesEl.Value.Trim(), out int pages) && pages > 0)
                return pages;
        }
        catch
        {
            // Ignore malformed or locked Office metadata; fallback cleanly
        }
        return 0;
    }

    private static int TryCountPptxSlidesFromZip(string pptxPath)
    {
        try
        {
            using var fs = new FileStream(pptxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Read);
            int count = 0;
            foreach (var entry in zip.Entries)
            {
                if (PptSlideRegex().IsMatch(entry.FullName))
                    count++;
            }
            return count;
        }
        catch
        {
            return 0;
        }
    }
}
