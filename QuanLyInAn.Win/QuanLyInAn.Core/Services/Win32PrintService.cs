using System.Diagnostics;
using System.Drawing.Printing;
using System.Runtime.InteropServices;
using System.Text;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class Win32PrintService
{
    private readonly Repository _repo;
    private readonly PdfProcessingService _pdfService;
    private readonly OfficeComPool? _officePool;
    private List<WindowsPrinterInfo>? _cachedPrinters;

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetDefaultPrinter(StringBuilder pszBuffer, ref int pcchBuffer);

    public Win32PrintService(Repository repo, PdfProcessingService pdfService, OfficeComPool? officePool = null)
    {
        _repo = repo;
        _pdfService = pdfService;
        _officePool = officePool;
    }

    public List<WindowsPrinterInfo> ListWindowsPrinters(bool forceRefresh = false)
    {
        if (!forceRefresh && _cachedPrinters != null)
            return _cachedPrinters;

        var result = new List<WindowsPrinterInfo>();
        string defaultPrinter = GetDefaultPrinterName();

        try
        {
            foreach (string name in PrinterSettings.InstalledPrinters)
            {
                bool supportsColor = false;
                bool supportsDuplex = true;
                try
                {
                    var ps = new PrinterSettings { PrinterName = name };
                    supportsColor = ps.SupportsColor;
                    supportsDuplex = ps.CanDuplex;
                }
                catch { }

                result.Add(new WindowsPrinterInfo
                {
                    WindowsName = name,
                    DisplayName = name,
                    IsDefault = string.Equals(name, defaultPrinter, StringComparison.OrdinalIgnoreCase),
                    SupportsColor = supportsColor,
                    SupportsDuplex = supportsDuplex
                });
            }
        }
        catch { }

        _cachedPrinters = result
            .OrderByDescending(p => p.IsDefault)
            .ThenBy(p => p.DisplayName, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return _cachedPrinters;
    }

    private static string GetDefaultPrinterName()
    {
        try
        {
            int len = 256;
            var sb = new StringBuilder(len);
            if (GetDefaultPrinter(sb, ref len))
                return sb.ToString();
        }
        catch { }
        return string.Empty;
    }

    public string FindSumatraExePath()
    {
        string configured = _repo.GetSetting("sumatra_path", "");
        if (!string.IsNullOrWhiteSpace(configured) && File.Exists(configured))
            return configured;

        string baseDir = AppContext.BaseDirectory;
        string[] candidates =
        [
            Path.Combine(baseDir, "tools", "SumatraPDF.exe"),
            Path.Combine(baseDir, "SumatraPDF.exe"),
            Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", "..", "tools", "SumatraPDF.exe")),
            Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", "..", "..", "tools", "SumatraPDF.exe")),
            @"C:\Program Files\SumatraPDF\SumatraPDF.exe",
            @"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe"
        ];

        return candidates.FirstOrDefault(File.Exists) ?? string.Empty;
    }

    public static string BuildSumatraPrintSettings(
        int copies = 1,
        int duplex = 1,
        int color = 0,
        string paper = "A4",
        bool collate = true,
        string? pageRange = null,
        string scaleMode = "fit",
        string? orientation = null)
    {
        var parts = new List<string>
        {
            copies > 1 ? $"{copies}x" : "1x",
            duplex switch
            {
                1 => "duplexlong",
                2 => "duplexshort",
                _ => "simplex"
            },
            color == 1 ? "color" : "monochrome"
        };

        string normPaper = TextHelper.NormalizePaperName(paper);
        if (!string.IsNullOrWhiteSpace(normPaper) && !normPaper.Equals("auto", StringComparison.OrdinalIgnoreCase))
            parts.Add($"paper={normPaper}");

        parts.Add(scaleMode switch
        {
            "noscale" => "noscale",
            "shrink" => "shrink",
            _ => "fit"
        });

        if (collate && copies > 1)
            parts.Add("collate");

        if (!string.IsNullOrWhiteSpace(orientation) && orientation is "portrait" or "landscape")
            parts.Add(orientation);

        if (!string.IsNullOrWhiteSpace(pageRange))
            parts.Add(pageRange.Trim());

        return string.Join(",", parts);
    }

    public (bool Success, string Message) PrintPdfSilent(
        string pdfPath,
        string printerName,
        int copies = 1,
        int duplex = 1,
        int color = 0,
        string paper = "A4",
        string layoutMode = "standard",
        int coverMode = 0,
        string? pageRange = null,
        string scaleMode = "fit",
        string orientation = "auto")
    {
        if (!File.Exists(pdfPath))
            return (false, "File PDF để in không tồn tại.");

        if (string.IsNullOrWhiteSpace(printerName))
            return (false, "Chưa chọn máy in.");

        string sumatra = FindSumatraExePath();
        if (string.IsNullOrEmpty(sumatra))
            return (false, "Không tìm thấy SumatraPDF.exe trong thư mục tools\\ để thực hiện in nhanh.");

        string printFile = pdfPath;
        int effectiveDuplex = duplex;
        string tempWorkDir = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "print_jobs");
        Directory.CreateDirectory(tempWorkDir);
        string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");

        try
        {
            if (layoutMode == "booklet" || duplex == 3)
            {
                string bookletOut = Path.Combine(tempWorkDir, $"booklet_{stamp}.pdf");
                printFile = _pdfService.CreateBookletPdf(pdfPath, bookletOut, paper);
                effectiveDuplex = 2; // duplexshort (lật cạnh ngắn cho sách gập đôi)
                pageRange = null;
            }
            else if (layoutMode == "2up")
            {
                string twoUpOut = Path.Combine(tempWorkDir, $"2up_{stamp}.pdf");
                printFile = _pdfService.Create2UpPdf(pdfPath, twoUpOut, paper);
                pageRange = null;
            }

            if (coverMode is 1 or 2 && layoutMode == "standard")
            {
                string coverOut = Path.Combine(tempWorkDir, $"cover_{stamp}.pdf");
                string bodyOut = Path.Combine(tempWorkDir, $"body_{stamp}.pdf");
                var (cPath, bPath) = _pdfService.SplitCoverAndBodyPdf(printFile, coverOut, bodyOut, coverMode);

                if (!string.IsNullOrEmpty(cPath))
                {
                    string coverSettings = BuildSumatraPrintSettings(copies, 0, color, paper, true, null, scaleMode, orientation);
                    var coverRes = RunSumatraPrint(sumatra, printerName, cPath, coverSettings);
                    if (!coverRes.Success) return coverRes;
                }

                if (!string.IsNullOrEmpty(bPath))
                {
                    string bodySettings = BuildSumatraPrintSettings(copies, effectiveDuplex, color, paper, true, null, scaleMode, orientation);
                    return RunSumatraPrint(sumatra, printerName, bPath, bodySettings);
                }

                return (true, "Đã gửi lệnh in bìa thành công.");
            }

            string settings = BuildSumatraPrintSettings(copies, effectiveDuplex, color, paper, true, pageRange, scaleMode, orientation);
            return RunSumatraPrint(sumatra, printerName, printFile, settings);
        }
        catch (Exception ex)
        {
            return (false, $"Lỗi gửi lệnh in: {ex.Message}");
        }
    }

    public (bool Success, int ExactPages, string Message) PrintOfficeDirect(
        string filePath,
        string printerName,
        int copies = 1,
        string? pageRange = null)
    {
        if (!File.Exists(filePath))
            return (false, 0, "File gốc không tồn tại.");
        if (string.IsNullOrWhiteSpace(printerName))
            return (false, 0, "Chưa chọn máy in.");
        if (_officePool == null)
            return (false, 0, "Chưa khởi tạo OfficeComPool.");

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext switch
        {
            ".doc" or ".docx" or ".rtf" => _officePool.PrintWordDirect(filePath, printerName, copies, pageRange),
            ".xls" or ".xlsx" => _officePool.PrintExcelDirect(filePath, printerName, copies),
            ".ppt" or ".pptx" => _officePool.PrintPowerPointDirect(filePath, printerName, copies),
            _ => (false, 0, $"Định dạng {ext} không hỗ trợ in trực tiếp.")
        };
    }

    public (bool Success, string Message) OpenWindowsPrintDialog(string filePath, string? printerName = null)
    {
        if (!File.Exists(filePath))
            return (false, "File để in không tồn tại.");

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext != ".pdf")
        {
            try
            {
                Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true, Verb = "print" });
                return (true, "Đã gửi lệnh in tới Windows/Office.");
            }
            catch (Exception ex)
            {
                return (false, $"Không thể mở lệnh in file Office: {ex.Message}");
            }
        }

        string sumatra = FindSumatraExePath();
        if (!string.IsNullOrEmpty(sumatra))
        {
            try
            {
                string args = string.IsNullOrWhiteSpace(printerName)
                    ? $"-print-dialog \"{filePath}\""
                    : $"-print-dialog -print-to \"{printerName}\" \"{filePath}\"";

                var psi = new ProcessStartInfo
                {
                    FileName = sumatra,
                    Arguments = args,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                Process.Start(psi);
                return (true, "Đã mở hộp thoại in Windows.");
            }
            catch (Exception ex)
            {
                return (false, $"Không thể mở hộp thoại in: {ex.Message}");
            }
        }

        try
        {
            Process.Start(new ProcessStartInfo(filePath) { UseShellExecute = true, Verb = "print" });
            return (true, "Đã gửi file tới hộp thoại in hệ thống.");
        }
        catch (Exception ex)
        {
            return (false, $"Không thể mở hộp thoại in hệ thống: {ex.Message}");
        }
    }

    private static (bool Success, string Message) RunSumatraPrint(string sumatraPath, string printerName, string pdfPath, string printSettings)
    {
        var psi = new ProcessStartInfo
        {
            FileName = sumatraPath,
            Arguments = $"-silent -print-to \"{printerName}\" -print-settings \"{printSettings}\" \"{pdfPath}\"",
            CreateNoWindow = true,
            UseShellExecute = false,
            RedirectStandardError = true,
            RedirectStandardOutput = true
        };

        using var proc = Process.Start(psi);
        if (proc == null)
            return (false, "Không thể khởi chạy tiến trình SumatraPDF.");

        if (!proc.WaitForExit(120000))
        {
            try { proc.Kill(); } catch { }
            return (false, "Quá thời gian chờ gửi lệnh in tới máy in.");
        }

        if (proc.ExitCode != 0)
        {
            string err = proc.StandardError.ReadToEnd();
            return (false, string.IsNullOrWhiteSpace(err)
                ? $"SumatraPDF trả về mã lỗi {proc.ExitCode}."
                : $"Lỗi in: {err}");
        }

        return (true, $"Đã gửi lệnh in tới [{printerName}] thành công.");
    }
}
