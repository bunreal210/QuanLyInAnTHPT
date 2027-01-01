using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using QuanLyInAn.Core.Data;

namespace QuanLyInAn.Core.Services;

public sealed class DocumentConverterService
{
    private readonly Repository _repo;
    private readonly PdfProcessingService _pdfService;
    private readonly OfficeComPool? _officePool;
    private static readonly string TempPdfDir = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "temp_pdf");

    public DocumentConverterService(Repository repo, PdfProcessingService pdfService, OfficeComPool? officePool = null)
    {
        _repo = repo;
        _pdfService = pdfService;
        _officePool = officePool;
        Directory.CreateDirectory(TempPdfDir);
    }

    public static string BuildTempPdfPath(string inputPath)
    {
        string abs = Path.GetFullPath(inputPath);
        string baseName = Path.GetFileNameWithoutExtension(abs);
        string sig = abs;
        try
        {
            var fi = new FileInfo(abs);
            sig = $"{abs}|{fi.LastWriteTimeUtc.Ticks}|{fi.Length}";
        }
        catch { }

        byte[] hash = MD5.HashData(Encoding.UTF8.GetBytes(sig));
        string digest = Convert.ToHexString(hash)[..12].ToLowerInvariant();
        return Path.Combine(TempPdfDir, $"{baseName}_{digest}.pdf");
    }

    public static void CleanOldTempFiles(int maxAgeHours = 12)
    {
        try
        {
            if (!Directory.Exists(TempPdfDir))
                return;

            DateTime cutoff = DateTime.UtcNow.AddHours(-maxAgeHours);
            foreach (string file in Directory.GetFiles(TempPdfDir))
            {
                try
                {
                    if (File.GetLastWriteTimeUtc(file) < cutoff)
                        File.Delete(file);
                }
                catch { }
            }
        }
        catch { }
    }

    public (bool Success, string PdfPath, int PageCount, string Error) ConvertToPdf(string inputPath)
    {
        if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
            return (false, string.Empty, 0, "File không tồn tại.");

        string ext = Path.GetExtension(inputPath).ToLowerInvariant();
        if (ext == ".pdf")
        {
            int count = _pdfService.GetPageCount(inputPath);
            return count > 0
                ? (true, inputPath, count, string.Empty)
                : (false, string.Empty, 0, "Không thể đọc file PDF.");
        }

        string outPdf = BuildTempPdfPath(inputPath);
        if (File.Exists(outPdf) && new FileInfo(outPdf).Length > 0)
        {
            int cachedPages = _pdfService.GetPageCount(outPdf);
            if (cachedPages > 0)
                return (true, outPdf, cachedPages, string.Empty);
        }

        bool converted = false;
        string error = string.Empty;

        if (ext is ".jpg" or ".jpeg" or ".png" or ".bmp" or ".gif" or ".tif" or ".tiff")
        {
            converted = ConvertImageToPdf(inputPath, outPdf, out error);
        }
        else if (ext is ".doc" or ".docx" or ".rtf")
        {
            converted = _officePool != null
                ? TryExportFromPool(_officePool.ExportWordToPdf(inputPath, outPdf), out error)
                : ConvertWordViaCom(inputPath, outPdf, out error);
            if (!converted)
                converted = ConvertViaLibreOffice(inputPath, outPdf, out error);
        }
        else if (ext is ".xls" or ".xlsx")
        {
            converted = _officePool != null
                ? TryExportFromPool(_officePool.ExportExcelToPdf(inputPath, outPdf), out error)
                : ConvertExcelViaCom(inputPath, outPdf, out error);
            if (!converted)
                converted = ConvertViaLibreOffice(inputPath, outPdf, out error);
        }
        else if (ext is ".ppt" or ".pptx")
        {
            converted = _officePool != null
                ? TryExportFromPool(_officePool.ExportPowerPointToPdf(inputPath, outPdf), out error)
                : ConvertPowerPointViaCom(inputPath, outPdf, out error);
            if (!converted)
                converted = ConvertViaLibreOffice(inputPath, outPdf, out error);
        }
        else
        {
            return (false, string.Empty, 0, $"Chưa hỗ trợ định dạng file: {ext}");
        }

        if (!converted || !File.Exists(outPdf))
            return (false, string.Empty, 0, string.IsNullOrEmpty(error) ? "Không thể chuyển đổi tài liệu sang PDF." : error);

        int pages = _pdfService.GetPageCount(outPdf);
        return pages > 0
            ? (true, outPdf, pages, string.Empty)
            : (false, string.Empty, 0, "File PDF sau chuyển đổi không hợp lệ.");
    }

    private static bool TryExportFromPool((bool Success, string Error) res, out string error)
    {
        error = res.Error;
        return res.Success;
    }

    private static bool ConvertImageToPdf(string imagePath, string outputPdfPath, out string error)
    {
        error = string.Empty;
        try
        {
            using var doc = new PdfDocument();
            using var xImg = XImage.FromFile(imagePath);
            var page = doc.AddPage();

            double a4W = 595.0;
            double a4H = 842.0;
            bool isLandscape = xImg.PixelWidth > xImg.PixelHeight;
            double pageW = isLandscape ? a4H : a4W;
            double pageH = isLandscape ? a4W : a4H;

            page.Width = XUnit.FromPoint(pageW);
            page.Height = XUnit.FromPoint(pageH);

            double margin = 20.0;
            double availW = pageW - 2 * margin;
            double availH = pageH - 2 * margin;
            double scale = Math.Min(availW / xImg.PointWidth, availH / xImg.PointHeight);
            double drawW = xImg.PointWidth * scale;
            double drawH = xImg.PointHeight * scale;
            double x = (pageW - drawW) / 2.0;
            double y = (pageH - drawH) / 2.0;

            using var gfx = XGraphics.FromPdfPage(page);
            gfx.DrawImage(xImg, x, y, drawW, drawH);
            doc.Save(outputPdfPath);
            return true;
        }
        catch (Exception ex)
        {
            error = $"Lỗi chuyển ảnh sang PDF: {ex.Message}";
            return false;
        }
    }

    private static bool ConvertWordViaCom(string inputPath, string outputPdfPath, out string error)
    {
        error = string.Empty;
        object? word = null;
        object? docs = null;
        object? doc = null;

        try
        {
            var type = Type.GetTypeFromProgID("Word.Application");
            if (type == null)
            {
                error = "Máy chưa cài Microsoft Word.";
                return false;
            }

            word = Activator.CreateInstance(type);
            if (word == null) return false;

            dynamic dWord = word;
            dWord.Visible = false;
            dWord.DisplayAlerts = 0;
            try { dWord.AutomationSecurity = 3; } catch { }

            docs = dWord.Documents;
            doc = ((dynamic)docs).Open(
                Path.GetFullPath(inputPath),
                ConfirmConversions: false,
                ReadOnly: true,
                AddToRecentFiles: false,
                PasswordDocument: "",
                Visible: false);
            ((dynamic)doc).ExportAsFixedFormat(
                OutputFileName: Path.GetFullPath(outputPdfPath),
                ExportFormat: 17,
                OpenAfterExport: false,
                OptimizeFor: 0);
            ((dynamic)doc).Close(SaveChanges: false);
            return File.Exists(outputPdfPath);
        }
        catch (Exception ex)
        {
            error = $"Lỗi chuyển Word qua Office COM: {ex.Message}";
            return false;
        }
        finally
        {
            ReleaseCom(doc);
            ReleaseCom(docs);
            if (word != null)
            {
                try { ((dynamic)word).Quit(SaveChanges: false); } catch { }
                ReleaseCom(word);
            }
        }
    }

    private static bool ConvertExcelViaCom(string inputPath, string outputPdfPath, out string error)
    {
        error = string.Empty;
        object? excel = null;
        object? workbooks = null;
        object? wb = null;

        try
        {
            var type = Type.GetTypeFromProgID("Excel.Application");
            if (type == null)
            {
                error = "Máy chưa cài Microsoft Excel.";
                return false;
            }

            excel = Activator.CreateInstance(type);
            if (excel == null) return false;

            dynamic dExcel = excel;
            dExcel.Visible = false;
            dExcel.DisplayAlerts = false;
            try { dExcel.AutomationSecurity = 3; } catch { }

            workbooks = dExcel.Workbooks;
            wb = ((dynamic)workbooks).Open(
                Path.GetFullPath(inputPath),
                UpdateLinks: 0,
                ReadOnly: true,
                IgnoreReadOnlyRecommended: true);
            ((dynamic)wb).ExportAsFixedFormat(0, Path.GetFullPath(outputPdfPath));
            ((dynamic)wb).Close(SaveChanges: false);
            return File.Exists(outputPdfPath);
        }
        catch (Exception ex)
        {
            error = $"Lỗi chuyển Excel qua Office COM: {ex.Message}";
            return false;
        }
        finally
        {
            ReleaseCom(wb);
            ReleaseCom(workbooks);
            if (excel != null)
            {
                try { ((dynamic)excel).Quit(); } catch { }
                ReleaseCom(excel);
            }
        }
    }

    private static bool ConvertPowerPointViaCom(string inputPath, string outputPdfPath, out string error)
    {
        error = string.Empty;
        object? ppt = null;
        object? presentations = null;
        object? pres = null;

        try
        {
            var type = Type.GetTypeFromProgID("PowerPoint.Application");
            if (type == null)
            {
                error = "Máy chưa cài Microsoft PowerPoint.";
                return false;
            }

            ppt = Activator.CreateInstance(type);
            if (ppt == null) return false;

            dynamic dPpt = ppt;
            presentations = dPpt.Presentations;
            pres = ((dynamic)presentations).Open(
                Path.GetFullPath(inputPath),
                ReadOnly: -1,
                Untitled: 0,
                WithWindow: 0);
            ((dynamic)pres).SaveAs(Path.GetFullPath(outputPdfPath), 32); // ppSaveAsPDF = 32
            ((dynamic)pres).Close();
            return File.Exists(outputPdfPath);
        }
        catch (Exception ex)
        {
            error = $"Lỗi chuyển PowerPoint qua Office COM: {ex.Message}";
            return false;
        }
        finally
        {
            ReleaseCom(pres);
            ReleaseCom(presentations);
            if (ppt != null)
            {
                try { ((dynamic)ppt).Quit(); } catch { }
                ReleaseCom(ppt);
            }
        }
    }

    private bool ConvertViaLibreOffice(string inputPath, string outputPdfPath, out string error)
    {
        error = string.Empty;
        string soffice = FindLibreOfficePath();
        if (string.IsNullOrEmpty(soffice))
        {
            error = "Không tìm thấy Microsoft Office hoặc LibreOffice để chuyển đổi file.";
            return false;
        }

        try
        {
            string outDir = Path.GetDirectoryName(outputPdfPath) ?? TempPdfDir;
            var psi = new ProcessStartInfo
            {
                FileName = soffice,
                Arguments = $"--headless --convert-to pdf --outdir \"{outDir}\" \"{Path.GetFullPath(inputPath)}\"",
                CreateNoWindow = true,
                UseShellExecute = false,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            using var proc = Process.Start(psi);
            if (proc == null)
                return false;

            // Drain stdout/stderr asynchronously to prevent pipe deadlocks
            var outTask = proc.StandardOutput.ReadToEndAsync();
            var errTask = proc.StandardError.ReadToEndAsync();
            if (!proc.WaitForExit(90000))
            {
                try { proc.Kill(entireProcessTree: true); } catch { }
                error = "Quá thời gian chờ LibreOffice chuyển đổi sang PDF (Timeout).";
                return false;
            }
            Task.WaitAll([outTask, errTask], 2000);

            string generated = Path.Combine(outDir, Path.GetFileNameWithoutExtension(inputPath) + ".pdf");
            if (File.Exists(generated))
            {
                if (!string.Equals(Path.GetFullPath(generated), Path.GetFullPath(outputPdfPath), StringComparison.OrdinalIgnoreCase))
                    File.Move(generated, outputPdfPath, overwrite: true);
                return File.Exists(outputPdfPath);
            }

            error = "LibreOffice không tạo được file PDF.";
            return false;
        }
        catch (Exception ex)
        {
            error = $"Lỗi chạy LibreOffice: {ex.Message}";
            return false;
        }
    }

    public string FindLibreOfficePath()
    {
        string configured = _repo.GetSetting("libreoffice_path", "");
        if (!string.IsNullOrWhiteSpace(configured) && File.Exists(configured))
            return configured;

        string[] candidates =
        [
            @"C:\Program Files\LibreOffice\program\soffice.exe",
            @"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
        ];
        return candidates.FirstOrDefault(File.Exists) ?? string.Empty;
    }

    private static void ReleaseCom(object? obj)
    {
        if (obj != null && Marshal.IsComObject(obj))
        {
            try { Marshal.ReleaseComObject(obj); } catch { }
        }
    }
}
