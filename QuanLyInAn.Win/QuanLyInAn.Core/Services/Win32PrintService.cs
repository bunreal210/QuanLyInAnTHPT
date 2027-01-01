using System.Diagnostics;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class Win32PrintService
{
    private readonly Repository _repo;
    private readonly PdfProcessingService _pdfService;
    private readonly WinDriverService _winDriver;
    private readonly OfficeComPool? _officePool;

    public Win32PrintService(
        Repository repo,
        PdfProcessingService pdfService,
        WinDriverService winDriver,
        OfficeComPool? officePool = null)
    {
        _repo = repo;
        _pdfService = pdfService;
        _winDriver = winDriver;
        _officePool = officePool;
    }

    public WinDriverService Driver => _winDriver;

    public List<WindowsPrinterInfo> ListWindowsPrinters(bool forceRefresh = false)
        => _winDriver.ListWindowsPrinters(forceRefresh);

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
        int? binCode = null,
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

        parts.Add(collate ? "collate" : "nocollate");

        if (binCode is > 0)
            parts.Add($"bin={binCode.Value}");

        if (!string.IsNullOrWhiteSpace(orientation) && orientation is "portrait" or "landscape")
            parts.Add(orientation);

        if (!string.IsNullOrWhiteSpace(pageRange))
            parts.Add(pageRange.Trim());

        return string.Join(",", parts);
    }

    public GdiPrintResult PrintPdfDocument(
        string printerName,
        string pdfPath,
        string engine = "gdi",
        byte[]? devModeBytes = null,
        string paper = "A4",
        int paperCode = 0,
        int duplex = 1,
        int color = 0,
        int copies = 1,
        bool collate = true,
        string tray = "auto",
        int trayCode = 0,
        int coverMode = 0,
        int coverTrayCode = 0,
        int coverDuplex = 0,
        int staple = 0,
        int mediaType = 0,
        int resolutionDpi = 0,
        string orientation = "auto",
        string scaleMode = "fit",
        int scalePercent = 100,
        int renderDpi = 300,
        string docTitle = "QuanLyInAn",
        CancellationToken cancellationToken = default,
        Action<int, int>? onPageProgress = null)
    {
        if (string.IsNullOrWhiteSpace(printerName))
            return new GdiPrintResult { Success = false, Error = "Chưa chọn máy in." };
        if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            return new GdiPrintResult { Success = false, Error = $"Không tìm thấy file PDF: {pdfPath}" };

        var caps = _winDriver.GetPrinterCapabilities(printerName);
        int resolvedPaperCode = paperCode;
        if (resolvedPaperCode <= 0)
        {
            string normP = TextHelper.NormalizePaperName(paper).ToUpperInvariant();
            resolvedPaperCode = caps.Papers.FirstOrDefault(p => p.Canonical.Equals(normP, StringComparison.OrdinalIgnoreCase))?.Code
                ?? normP switch
                {
                    "A3" => 8, "A4" => 9, "A5" => 11, "LETTER" => 1, "LEGAL" => 5, "B4" => 12, "B5" => 13, _ => 9
                };
        }

        int resolvedTrayCode = trayCode > 0 ? trayCode : ResolveTrayCode(caps, tray);
        int resolvedCoverTray = coverTrayCode > 0 ? coverTrayCode : ResolveTrayCode(caps, "tray2");

        GdiPrintResult RunSingle(string targetPdf, int targetDuplex, int targetTray, int targetCopies, int? targetStaple, string subTitle)
        {
            if (string.Equals(engine, "gdi", StringComparison.OrdinalIgnoreCase))
            {
                var overrides = new DevModeOverrides
                {
                    PaperCode = resolvedPaperCode,
                    Duplex = targetDuplex,
                    Color = color,
                    Copies = targetCopies,
                    Collate = collate,
                    TrayCode = targetTray > 0 ? targetTray : null,
                    MediaType = mediaType > 0 ? mediaType : null,
                    ResolutionDpi = resolutionDpi > 0 ? resolutionDpi : null,
                    Orientation = orientation is "portrait" or "landscape" ? orientation : null,
                    Staple = targetStaple
                };

                return _winDriver.PrintPdfViaGdi(
                    printerName: printerName,
                    pdfPath: targetPdf,
                    devModeBytes: devModeBytes,
                    overrides: overrides,
                    docTitle: subTitle,
                    scaleMode: scaleMode,
                    scalePercent: scalePercent,
                    orientationMode: orientation,
                    renderDpi: renderDpi,
                    copies: targetCopies,
                    collate: collate,
                    cancellationToken: cancellationToken,
                    onPageProgress: onPageProgress);
            }

            string sumatra = FindSumatraExePath();
            if (string.IsNullOrEmpty(sumatra))
                return new GdiPrintResult { Success = false, Engine = "sumatra", Error = "Không tìm thấy SumatraPDF.exe trong thư mục tools\\." };

            string sumScale = scaleMode switch
            {
                "shrink" => "shrink",
                "actual" or "custom" => "noscale",
                _ => "fit"
            };
            string settingsStr = BuildSumatraPrintSettings(
                copies: targetCopies,
                duplex: targetDuplex,
                color: color,
                paper: paper,
                collate: collate,
                binCode: targetTray > 0 ? targetTray : null,
                scaleMode: sumScale,
                orientation: orientation is "portrait" or "landscape" ? orientation : null);

            var (ok, msg) = RunSumatraPrintWithFallback(sumatra, printerName, targetPdf, settingsStr);
            return new GdiPrintResult
            {
                Success = ok,
                Engine = "sumatra",
                Message = ok ? msg : string.Empty,
                Error = ok ? string.Empty : msg
            };
        }

        // coverMode == 3: Toan bo tai lieu in bang khay bia & che do mat bia
        if (coverMode == 3)
        {
            int targetTray = resolvedCoverTray > 0 ? resolvedCoverTray : resolvedTrayCode;
            return RunSingle(pdfPath, coverDuplex, targetTray, copies, staple, docTitle);
        }

        // Tach bia rieng (1: bia truoc, 4: bia sau, 2: ca bia truoc & sau)
        if (coverMode is 1 or 2 or 4)
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "cover_split");
            Directory.CreateDirectory(tempDir);
            string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss_fff");

            var (frontPdf, bodyPdf, backPdf) = _pdfService.SplitCoverPartsPdf(pdfPath, tempDir, stamp, coverMode, coverDuplex);
            var steps = new List<(string? Pdf, int Dup, int Tray, string Label, bool ApplyStaple)>
            {
                (frontPdf, coverDuplex, resolvedCoverTray, "Bìa trước", false),
                (bodyPdf, duplex, resolvedTrayCode, "Ruột", true),
                (backPdf, coverDuplex, resolvedCoverTray, "Bìa sau", false)
            };

            GdiPrintResult? lastSuccess = null;
            int totalPagesSent = 0;

            if (copies > 1 && collate)
            {
                // When collating cover + body sets, send one complete [Front -> Body -> Back] set per copy
                for (int copyIdx = 0; copyIdx < copies; copyIdx++)
                {
                    if (cancellationToken.IsCancellationRequested)
                        return new GdiPrintResult { Success = false, Cancelled = true, Engine = engine, Error = "Đã hủy lệnh in." };

                    foreach (var (partPdf, partDup, partTray, partLabel, partStaple) in steps)
                    {
                        if (string.IsNullOrEmpty(partPdf) || !File.Exists(partPdf))
                            continue;

                        var res = RunSingle(partPdf, partDup, partTray, 1, partStaple ? staple : 0, $"{docTitle} [Bộ {copyIdx + 1} - {partLabel}]");
                        if (!res.Success) return res;
                        totalPagesSent += res.PagesSent;
                        lastSuccess = res;
                    }
                }
            }
            else
            {
                foreach (var (partPdf, partDup, partTray, partLabel, partStaple) in steps)
                {
                    if (string.IsNullOrEmpty(partPdf) || !File.Exists(partPdf))
                        continue;

                    var res = RunSingle(partPdf, partDup, partTray, copies, partStaple ? staple : 0, $"{docTitle} [{partLabel}]");
                    if (!res.Success) return res;
                    totalPagesSent += res.PagesSent;
                    lastSuccess = res;
                }
            }

            if (lastSuccess != null)
            {
                string trayDesc = resolvedCoverTray > 0 ? $"Khay mã {resolvedCoverTray}" : "Khay bìa";
                string covDupDesc = coverDuplex == 0 ? "1 mặt" : (coverDuplex == 2 ? "2 mặt ngắn" : "2 mặt dài");
                lastSuccess.PagesSent = totalPagesSent;
                lastSuccess.Message = $"Đã in tách bìa ({trayDesc}, bìa {covDupDesc}) + ruột ({copies} bộ) thành công tới '{printerName}'.";
                return lastSuccess;
            }

            return new GdiPrintResult { Success = false, Engine = engine, Error = "Không có trang nào để in." };
        }

        return RunSingle(pdfPath, duplex, resolvedTrayCode, copies, staple, docTitle);
    }

    private static int ResolveTrayCode(PrinterCapabilities caps, string? trayKey)
    {
        if (string.IsNullOrWhiteSpace(trayKey) || trayKey.Equals("auto", StringComparison.OrdinalIgnoreCase))
            return 0;

        string clean = trayKey.Replace(" ", "").Replace("_", "").Replace("-", "").ToLowerInvariant();
        foreach (var b in caps.Bins)
        {
            string bClean = b.Name.Replace(" ", "").Replace("_", "").Replace("-", "").ToLowerInvariant();
            if (bClean == clean || bClean.Contains(clean, StringComparison.OrdinalIgnoreCase))
                return b.Code;
        }

        // Vietnamese alias fallback (e.g. tray2 <-> khay2, bypass <-> manual/khaytay)
        if (clean.StartsWith("tray") && int.TryParse(clean[4..], out int trayNum))
        {
            string khayAlias = $"khay{trayNum}";
            foreach (var b in caps.Bins)
            {
                string bClean = b.Name.Replace(" ", "").Replace("_", "").Replace("-", "").ToLowerInvariant();
                if (bClean.Contains(khayAlias, StringComparison.OrdinalIgnoreCase))
                    return b.Code;
            }
        }
        else if (clean is "bypass" or "manual" or "khaytay")
        {
            foreach (var b in caps.Bins)
            {
                string bClean = b.Name.Replace(" ", "").Replace("_", "").Replace("-", "").ToLowerInvariant();
                if (bClean.Contains("bypass") || bClean.Contains("manual") || bClean.Contains("khaytay"))
                    return b.Code;
            }
        }

        // Only use generic Windows DMBIN fallback when driver reports no bin list at all
        if (caps.Bins.Count == 0)
        {
            if (clean == "tray1") return 1;
            if (clean == "tray2") return 2;
            if (clean == "bypass") return 4;
        }
        return 0;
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

    public static string CreateSampleTestPdf(string outputPdfPath, string testTitle = "BẢN IN THỬ NGHIỆM")
    {
        string? dir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);

        QuestPDF.Settings.License = LicenseType.Community;
        QuestPDF.Settings.UseSystemFonts = true;

        Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.Margin(45);
                page.DefaultTextStyle(x => x.FontFamily("Segoe UI").FontSize(11).FontColor(Colors.Black));

                page.Content().Border(2).BorderColor("#1A56DB").Padding(20).Column(col =>
                {
                    col.Spacing(10);
                    col.Item().Text("HỆ THỐNG QUẢN LÝ IN ẤN TRƯỜNG THPT").FontSize(16).Bold().FontColor("#1A56DB");
                    col.Item().Text($"TRANG 1 (MẶT TRƯỚC) - {testTitle}").FontSize(12.5f).Bold().FontColor("#B91C1C");
                    col.Item().PaddingTop(8).Text("Mục tiêu kiểm tra:").Bold();
                    col.Item().Text("1. Khổ giấy & Co giãn (A4 / A3 / A5)");
                    col.Item().Text("2. In 2 mặt tự động (Trang 2 phải nằm ở mặt sau)");
                    col.Item().Text("3. Màu sắc (Nếu chọn Đen trắng, các ô màu sẽ ra sắc xám)");

                    col.Item().PaddingTop(10).Row(row =>
                    {
                        row.Spacing(12);
                        void Swatch(string label, string hex)
                        {
                            row.AutoItem().Column(c =>
                            {
                                c.Item().Width(65).Height(55).Background(hex);
                                c.Item().PaddingTop(4).AlignCenter().Text(label).Bold();
                            });
                        }
                        Swatch("ĐỎ", "#DC2626");
                        Swatch("LỤC", "#16A34A");
                        Swatch("LAM", "#2563EB");
                        Swatch("VÀNG", "#EAB308");
                        Swatch("ĐEN", "#18181B");
                    });

                    col.Item().PaddingTop(16).Text("=== ĐÂY LÀ TRANG SỐ 1 (MẶT TRƯỚC) ===").Bold().FontColor(Colors.Grey.Darken2);
                });
            });

            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.Margin(45);
                page.DefaultTextStyle(x => x.FontFamily("Segoe UI").FontSize(11).FontColor(Colors.Black));

                page.Content().Border(2).BorderColor("#B45309").Padding(20).Column(col =>
                {
                    col.Spacing(10);
                    col.Item().Text("HỆ THỐNG QUẢN LÝ IN ẤN TRƯỜNG THPT").FontSize(16).Bold().FontColor("#B45309");
                    col.Item().Text("TRANG 2 (MẶT SAU - KIỂM TRA DUPLEX & GHIM)").FontSize(12.5f).Bold().FontColor("#15803D");
                    col.Item().PaddingTop(10).Text("Kiểm tra hướng lật giấy:").Bold();
                    col.Item().Text("- Lật cạnh dài: Chiều chữ trang 2 cùng chiều trang 1 khi lật ngang.");
                    col.Item().Text("- Lật cạnh ngắn: Dùng cho tài liệu in ngang hoặc sách Booklet.");
                    col.Item().PaddingTop(20).Text("=== ĐÂY LÀ TRANG SỐ 2 (MẶT SAU) ===").Bold().FontColor(Colors.Grey.Darken2);
                });
            });
        }).GeneratePdf(outputPdfPath);

        return outputPdfPath;
    }

    private static (bool Success, string Message) RunSumatraPrintWithFallback(
        string sumatraPath,
        string printerName,
        string pdfPath,
        string printSettings)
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

        var outTask = proc.StandardOutput.ReadToEndAsync();
        var errTask = proc.StandardError.ReadToEndAsync();
        if (!proc.WaitForExit(90000))
        {
            try { proc.Kill(entireProcessTree: true); } catch { }
            return (false, "Quá thời gian chờ gửi lệnh in (Timeout).");
        }
        Task.WaitAll([outTask, errTask], 2000);

        if (proc.ExitCode == 0)
            return (true, $"Đã gửi thành công lệnh in (SumatraPDF: {printSettings}) tới máy in: {printerName}");

        // Do NOT silently fall back to bare -print-to / ShellExecute printto because that drops ALL user print settings!
        string err = errTask.IsCompletedSuccessfully ? errTask.Result : string.Empty;
        return (false, string.IsNullOrWhiteSpace(err)
            ? $"SumatraPDF thất bại với mã lỗi {proc.ExitCode}. Hãy chuyển Động cơ in sang 'Windows Driver GDI' trong Cài đặt để áp dụng đầy đủ cấu hình."
            : err);
    }
}
