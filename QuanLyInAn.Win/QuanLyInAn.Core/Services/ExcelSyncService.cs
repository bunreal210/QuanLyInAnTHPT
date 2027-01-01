using ClosedXML.Excel;
using Dapper;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class ExcelSyncService
{
    private readonly DatabaseService _db;
    private readonly Repository _repo;
    private readonly StorageService _storage;
    private readonly object _exportLock = new();

    public ExcelSyncService(DatabaseService db, Repository repo, StorageService storage)
    {
        _db = db;
        _repo = repo;
        _storage = storage;
    }

    public string GetExcelFilePath()
    {
        string path = _repo.GetSetting("excel_path", @"D:\DeDaIn\TongHopInAn.xlsx");
        try
        {
            string? root = Path.GetPathRoot(path);
            if (!string.IsNullOrEmpty(root) && !Directory.Exists(root))
                path = Path.Combine(_storage.GetStorageBaseDir(), "TongHopInAn.xlsx");

            string? parent = Path.GetDirectoryName(Path.GetFullPath(path));
            if (!string.IsNullOrEmpty(parent))
                Directory.CreateDirectory(parent);
            return path;
        }
        catch
        {
            string fallback = Path.Combine(DatabaseService.GetAppDataDir(), "DeDaIn", "TongHopInAn.xlsx");
            Directory.CreateDirectory(Path.GetDirectoryName(fallback)!);
            return fallback;
        }
    }

    public static bool IsFileLocked(string filePath)
    {
        if (!File.Exists(filePath))
            return false;
        try
        {
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
            return false;
        }
        catch
        {
            return true;
        }
    }

    public (bool Success, string Message) ExportFullExcel(string? outputPath = null)
    {
        lock (_exportLock)
        {
            bool isDefaultTarget = string.IsNullOrWhiteSpace(outputPath);
            outputPath ??= GetExcelFilePath();

            string? dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(dir))
                Directory.CreateDirectory(dir);

            if (IsFileLocked(outputPath))
            {
                string msg = "File Excel đang được mở bởi Microsoft Excel hoặc chương trình khác. Vui lòng đóng file rồi thử lại.";
                if (isDefaultTarget)
                {
                    try { _repo.MarkSyncQueueFailed(msg); } catch { }
                }
                return (false, msg);
            }

            try
            {
                using var wb = new XLWorkbook();
                using var conn = _db.CreateConnection();

                // ==================== SHEET 1: NHẬT KÝ IN ====================
                var wsLog = wb.Worksheets.Add("Nhật ký in");
                string[] headersLog =
                [
                    "Mã in", "Ngày giờ", "Máy tính", "Người yêu cầu", "Loại", "Lớp liên quan",
                    "Tên đề / Tài liệu", "Định dạng", "Số trang", "Khoảng trang", "Số bản",
                    "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ", "Máy in", "Khổ giấy",
                    "Chế độ bìa", "Chế độ mặt", "Màu sắc", "Đơn giá (đ)", "Thành tiền (đ)",
                    "Miễn phí", "Lý do", "Trạng thái", "Thanh toán", "Ghi chú", "Đường dẫn file"
                ];

                static string ColLetter(int oneBased)
                {
                    string res = "";
                    int n = oneBased;
                    while (n > 0)
                    {
                        int rem = (n - 1) % 26;
                        res = (char)('A' + rem) + res;
                        n = (n - 1) / 26;
                    }
                    return res;
                }

                int colIdx(string header) => Array.IndexOf(headersLog, header) + 1;

                for (int c = 0; c < headersLog.Length; c++)
                {
                    var cell = wsLog.Cell(1, c + 1);
                    cell.Value = headersLog[c];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontName = "Segoe UI";
                    cell.Style.Font.FontSize = 11;
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79");
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                    cell.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                }

                var jobs = conn.Query<PrintJob>("""
                    SELECT j.*, r.name AS RequesterName, r.type AS RequesterType
                    FROM print_jobs j
                    LEFT JOIN requesters r ON j.requester_id = r.id
                    ORDER BY j.id ASC;
                    """).ToList();

                int cA3 = colIdx("Tờ A3");
                int cA4Reg = colIdx("Tờ A4 thường");
                int cA4Cov = colIdx("Tờ A4 bìa");
                int cSheets = colIdx("Tổng số tờ");
                int cUnitPrice = colIdx("Đơn giá (đ)");
                int cAmount = colIdx("Thành tiền (đ)");

                int rowIdx = 2;
                foreach (var job in jobs)
                {
                    string reqType = job.RequesterType switch
                    {
                        "teacher" => "Giáo viên",
                        "class" => "Lớp",
                        _ => "Khác"
                    };
                    var (a3Val, a4RegVal, a4CovVal) = PaperBreakdownHelper.ResolveJobPaperBreakdown(job);

                    wsLog.Cell(rowIdx, 1).Value = job.Id;
                    wsLog.Cell(rowIdx, 2).Value = job.CreatedAt;
                    wsLog.Cell(rowIdx, 3).Value = job.MachineName ?? "";
                    wsLog.Cell(rowIdx, 4).Value = job.RequesterName ?? "Khác";
                    wsLog.Cell(rowIdx, 5).Value = reqType;
                    wsLog.Cell(rowIdx, 6).Value = job.RelatedClasses ?? "";
                    wsLog.Cell(rowIdx, 7).Value = job.Title;
                    wsLog.Cell(rowIdx, 8).Value = job.FileType;
                    wsLog.Cell(rowIdx, 9).Value = job.Pages;
                    wsLog.Cell(rowIdx, 10).Value = string.IsNullOrWhiteSpace(job.PageRange) ? "Tất cả" : job.PageRange;
                    wsLog.Cell(rowIdx, 11).Value = job.Copies;
                    wsLog.Cell(rowIdx, cA3).Value = a3Val;
                    wsLog.Cell(rowIdx, cA4Reg).Value = a4RegVal;
                    wsLog.Cell(rowIdx, cA4Cov).Value = a4CovVal;
                    wsLog.Cell(rowIdx, cSheets).Value = job.Sheets;
                    wsLog.Cell(rowIdx, 16).Value = job.PrinterName ?? "";
                    wsLog.Cell(rowIdx, 17).Value = job.Paper;
                    wsLog.Cell(rowIdx, 18).Value = PaperBreakdownHelper.FormatCoverModeVn(job.CoverMode);
                    wsLog.Cell(rowIdx, 19).Value = job.DuplexDisplay;
                    wsLog.Cell(rowIdx, 20).Value = job.Color == 1 ? "Màu" : "Đen trắng";
                    wsLog.Cell(rowIdx, cUnitPrice).Value = job.UnitPrice;
                    wsLog.Cell(rowIdx, cAmount).Value = job.Amount;
                    wsLog.Cell(rowIdx, 23).Value = job.IsFree == 1 ? "Có" : "Không";
                    wsLog.Cell(rowIdx, 24).Value = job.OverrideReason ?? "";
                    wsLog.Cell(rowIdx, 25).Value = job.Status;
                    wsLog.Cell(rowIdx, 26).Value = job.PaidStatus == "paid" ? "Đã thu" : "Chưa thu";
                    wsLog.Cell(rowIdx, 27).Value = job.Note ?? "";
                    wsLog.Cell(rowIdx, 28).Value = job.SavedPath ?? "";

                    foreach (int cNum in new[] { cA3, cA4Reg, cA4Cov, cSheets })
                        wsLog.Cell(rowIdx, cNum).Style.NumberFormat.Format = "#,##0";
                    wsLog.Cell(rowIdx, cUnitPrice).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsLog.Cell(rowIdx, cAmount).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsLog.Range(rowIdx, 1, rowIdx, headersLog.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsLog.Range(rowIdx, 1, rowIdx, headersLog.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    rowIdx++;
                }

                wsLog.SheetView.FreezeRows(1);
                wsLog.Range(1, 1, Math.Max(jobs.Count + 1, 1), headersLog.Length).SetAutoFilter();

                bool hasJobs = jobs.Count > 0;
                int lastRow = jobs.Count + 1;

                string lReq = ColLetter(colIdx("Người yêu cầu"));
                string lType = ColLetter(colIdx("Loại"));
                string lRel = ColLetter(colIdx("Lớp liên quan"));
                string lA3 = ColLetter(cA3);
                string lA4Reg = ColLetter(cA4Reg);
                string lA4Cov = ColLetter(cA4Cov);
                string lSheets = ColLetter(cSheets);
                string lAmt = ColLetter(cAmount);
                string lStat = ColLetter(colIdx("Trạng thái"));

                string rReq = $"'Nhật ký in'!${lReq}$2:${lReq}${lastRow}";
                string rType = $"'Nhật ký in'!${lType}$2:${lType}${lastRow}";
                string rRel = $"'Nhật ký in'!${lRel}$2:${lRel}${lastRow}";
                string rA3 = $"'Nhật ký in'!${lA3}$2:${lA3}${lastRow}";
                string rA4Reg = $"'Nhật ký in'!${lA4Reg}$2:${lA4Reg}${lastRow}";
                string rA4Cov = $"'Nhật ký in'!${lA4Cov}$2:${lA4Cov}${lastRow}";
                string rSheets = $"'Nhật ký in'!${lSheets}$2:${lSheets}${lastRow}";
                string rAmt = $"'Nhật ký in'!${lAmt}$2:${lAmt}${lastRow}";
                string rStat = $"'Nhật ký in'!${lStat}$2:${lStat}${lastRow}";

                var totalBg = XLColor.FromHtml("#E8EEF5");
                var totalFg = XLColor.FromHtml("#1F4E79");

                // ==================== SHEET 2: TỔNG HỢP GIÁO VIÊN ====================
                var wsTeacher = wb.Worksheets.Add("Tổng hợp Giáo viên");
                string[] headersTeacher =
                [
                    "Mã GV", "Họ và tên giáo viên", "Tổ chuyên môn", "Tổng lượt in",
                    "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ in", "Thành tiền (đ)", "Ghi chú"
                ];
                for (int c = 0; c < headersTeacher.Length; c++)
                {
                    var cell = wsTeacher.Cell(1, c + 1);
                    cell.Value = headersTeacher[c];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#2F5597");
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                var teachers = conn.Query<Requester>(
                    "SELECT * FROM requesters WHERE type = 'teacher' AND active = 1 ORDER BY name ASC").ToList();
                int tRow = 2;
                foreach (var t in teachers)
                {
                    wsTeacher.Cell(tRow, 1).Value = t.Id;
                    wsTeacher.Cell(tRow, 2).Value = t.Name;
                    wsTeacher.Cell(tRow, 3).Value = t.Department ?? "";
                    if (hasJobs)
                    {
                        wsTeacher.Cell(tRow, 4).FormulaA1 = $"COUNTIFS({rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsTeacher.Cell(tRow, 5).FormulaA1 = $"SUMIFS({rA3}, {rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsTeacher.Cell(tRow, 6).FormulaA1 = $"SUMIFS({rA4Reg}, {rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsTeacher.Cell(tRow, 7).FormulaA1 = $"SUMIFS({rA4Cov}, {rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsTeacher.Cell(tRow, 8).FormulaA1 = $"SUMIFS({rSheets}, {rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsTeacher.Cell(tRow, 9).FormulaA1 = $"SUMIFS({rAmt}, {rReq}, B{tRow}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                    }
                    else
                    {
                        for (int cNum = 4; cNum <= 9; cNum++)
                            wsTeacher.Cell(tRow, cNum).Value = 0;
                    }
                    wsTeacher.Cell(tRow, 10).Value = t.Note ?? "";
                    for (int cNum = 4; cNum <= 8; cNum++)
                        wsTeacher.Cell(tRow, cNum).Style.NumberFormat.Format = "#,##0";
                    wsTeacher.Cell(tRow, 9).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsTeacher.Range(tRow, 1, tRow, headersTeacher.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsTeacher.Range(tRow, 1, tRow, headersTeacher.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    tRow++;
                }

                int lastTeacherRow = Math.Max(tRow - 1, 1);
                wsTeacher.Cell(tRow, 2).Value = "TỔNG CỘNG";
                if (teachers.Count > 0)
                {
                    wsTeacher.Cell(tRow, 4).FormulaA1 = $"SUM(D2:D{lastTeacherRow})";
                    wsTeacher.Cell(tRow, 5).FormulaA1 = $"SUM(E2:E{lastTeacherRow})";
                    wsTeacher.Cell(tRow, 6).FormulaA1 = $"SUM(F2:F{lastTeacherRow})";
                    wsTeacher.Cell(tRow, 7).FormulaA1 = $"SUM(G2:G{lastTeacherRow})";
                    wsTeacher.Cell(tRow, 8).FormulaA1 = $"SUM(H2:H{lastTeacherRow})";
                    wsTeacher.Cell(tRow, 9).FormulaA1 = $"SUM(I2:I{lastTeacherRow})";
                }
                else
                {
                    for (int cNum = 4; cNum <= 9; cNum++) wsTeacher.Cell(tRow, cNum).Value = 0;
                }
                var tTotRange = wsTeacher.Range(tRow, 1, tRow, headersTeacher.Length);
                tTotRange.Style.Font.Bold = true;
                tTotRange.Style.Font.FontColor = totalFg;
                tTotRange.Style.Fill.BackgroundColor = totalBg;
                tTotRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                tTotRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                for (int cNum = 4; cNum <= 8; cNum++) wsTeacher.Cell(tRow, cNum).Style.NumberFormat.Format = "#,##0";
                wsTeacher.Cell(tRow, 9).Style.NumberFormat.Format = "#,##0 \"đ\"";
                wsTeacher.SheetView.FreezeRows(1);
                wsTeacher.Range(1, 1, lastTeacherRow, headersTeacher.Length).SetAutoFilter();

                // ==================== SHEET 3: TỔNG HỢP 42 LỚP ====================
                var wsClass = wb.Worksheets.Add("Tổng hợp 42 Lớp");
                string[] headersClass =
                [
                    "Khối", "Lớp", "Tổng lượt in",
                    "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ in", "Thành tiền (đ)"
                ];
                for (int c = 0; c < headersClass.Length; c++)
                {
                    var cell = wsClass.Cell(1, c + 1);
                    cell.Value = headersClass[c];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#2F5597");
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                var classes = conn.Query<Requester>(
                    "SELECT * FROM requesters WHERE type = 'class' AND active = 1 ORDER BY grade ASC, name ASC").ToList();
                int cRow = 2;
                foreach (var c in classes)
                {
                    wsClass.Cell(cRow, 1).Value = c.Grade.HasValue ? $"Khối {c.Grade}" : "";
                    wsClass.Cell(cRow, 2).Value = c.Name;
                    if (hasJobs)
                    {
                        string matchExpr = $"--((({rReq}=B{cRow}) + ISNUMBER(SEARCH(\",\" & B{cRow} & \",\", \",\" & SUBSTITUTE(SUBSTITUTE({rRel}, \";\", \",\"), \" \", \"\") & \",\"))) > 0)";
                        string validExpr = $"--({rStat}<>\"cancelled\"), --({rStat}<>\"error\")";
                        wsClass.Cell(cRow, 3).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr})";
                        wsClass.Cell(cRow, 4).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr}, {rA3})";
                        wsClass.Cell(cRow, 5).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr}, {rA4Reg})";
                        wsClass.Cell(cRow, 6).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr}, {rA4Cov})";
                        wsClass.Cell(cRow, 7).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr}, {rSheets})";
                        wsClass.Cell(cRow, 8).FormulaA1 = $"SUMPRODUCT({matchExpr}, {validExpr}, {rAmt})";
                    }
                    else
                    {
                        for (int cNum = 3; cNum <= 8; cNum++)
                            wsClass.Cell(cRow, cNum).Value = 0;
                    }
                    for (int cNum = 3; cNum <= 7; cNum++)
                        wsClass.Cell(cRow, cNum).Style.NumberFormat.Format = "#,##0";
                    wsClass.Cell(cRow, 8).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsClass.Range(cRow, 1, cRow, headersClass.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsClass.Range(cRow, 1, cRow, headersClass.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    cRow++;
                }

                int lastClassRow = Math.Max(cRow - 1, 1);
                wsClass.Cell(cRow, 2).Value = "TỔNG CỘNG";
                if (classes.Count > 0)
                {
                    wsClass.Cell(cRow, 3).FormulaA1 = $"SUM(C2:C{lastClassRow})";
                    wsClass.Cell(cRow, 4).FormulaA1 = $"SUM(D2:D{lastClassRow})";
                    wsClass.Cell(cRow, 5).FormulaA1 = $"SUM(E2:E{lastClassRow})";
                    wsClass.Cell(cRow, 6).FormulaA1 = $"SUM(F2:F{lastClassRow})";
                    wsClass.Cell(cRow, 7).FormulaA1 = $"SUM(G2:G{lastClassRow})";
                    wsClass.Cell(cRow, 8).FormulaA1 = $"SUM(H2:H{lastClassRow})";
                }
                else
                {
                    for (int cNum = 3; cNum <= 8; cNum++) wsClass.Cell(cRow, cNum).Value = 0;
                }
                var cTotRange = wsClass.Range(cRow, 1, cRow, headersClass.Length);
                cTotRange.Style.Font.Bold = true;
                cTotRange.Style.Font.FontColor = totalFg;
                cTotRange.Style.Fill.BackgroundColor = totalBg;
                cTotRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                cTotRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                for (int cNum = 3; cNum <= 7; cNum++) wsClass.Cell(cRow, cNum).Style.NumberFormat.Format = "#,##0";
                wsClass.Cell(cRow, 8).Style.NumberFormat.Format = "#,##0 \"đ\"";
                wsClass.SheetView.FreezeRows(1);

                // ==================== SHEET 4: TỔNG HỢP THEO LOẠI GIẤY ====================
                var wsPaper = wb.Worksheets.Add("Tổng hợp theo loại giấy");
                string[] headersPaper = ["Loại giấy", "Số tờ đã in", "Tỷ lệ (%)", "Số ram ước tính (500 tờ/ram)"];
                for (int c = 0; c < headersPaper.Length; c++)
                {
                    var cell = wsPaper.Cell(1, c + 1);
                    cell.Value = headersPaper[c];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E79");
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                string[] paperLabels = ["Giấy A3", "Giấy A4 thường", "Giấy A4 bìa", "Khổ giấy khác", "TỔNG CỘNG"];
                for (int i = 0; i < paperLabels.Length; i++)
                {
                    int r = i + 2;
                    wsPaper.Cell(r, 1).Value = paperLabels[i];
                    if (i == 0)
                    {
                        if (hasJobs) wsPaper.Cell(r, 2).FormulaA1 = $"SUMIFS({rA3}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        else wsPaper.Cell(r, 2).Value = 0;
                    }
                    else if (i == 1)
                    {
                        if (hasJobs) wsPaper.Cell(r, 2).FormulaA1 = $"SUMIFS({rA4Reg}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        else wsPaper.Cell(r, 2).Value = 0;
                    }
                    else if (i == 2)
                    {
                        if (hasJobs) wsPaper.Cell(r, 2).FormulaA1 = $"SUMIFS({rA4Cov}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        else wsPaper.Cell(r, 2).Value = 0;
                    }
                    else if (i == 3)
                    {
                        wsPaper.Cell(r, 2).FormulaA1 = "MAX(0, B6-SUM(B2:B4))";
                    }
                    else
                    {
                        if (hasJobs) wsPaper.Cell(r, 2).FormulaA1 = $"SUMIFS({rSheets}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        else wsPaper.Cell(r, 2).Value = 0;
                    }

                    wsPaper.Cell(r, 3).FormulaA1 = i == 4 ? "IF($B$6>0, SUM(C2:C5), 0)" : $"IF($B$6>0, B{r}/$B$6, 0)";
                    wsPaper.Cell(r, 4).FormulaA1 = $"B{r}/500";
                    wsPaper.Cell(r, 2).Style.NumberFormat.Format = "#,##0";
                    wsPaper.Cell(r, 3).Style.NumberFormat.Format = "0.0%";
                    wsPaper.Cell(r, 4).Style.NumberFormat.Format = "0.00";

                    var rng = wsPaper.Range(r, 1, r, 4);
                    rng.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    rng.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    if (i == 4)
                    {
                        rng.Style.Font.Bold = true;
                        rng.Style.Font.FontColor = totalFg;
                        rng.Style.Fill.BackgroundColor = totalBg;
                    }
                }

                wsPaper.Cell(8, 1).Value = "PHÂN BỔ THEO NHÓM ĐỐI TƯỢNG";
                wsPaper.Cell(8, 1).Style.Font.Bold = true;
                wsPaper.Cell(8, 1).Style.Font.FontColor = totalFg;

                string[] headersGroup = ["Đối tượng", "Số lượt in", "Tờ A3", "Tờ A4 thường", "Tờ A4 bìa", "Tổng số tờ", "Thành tiền (đ)"];
                for (int c = 0; c < headersGroup.Length; c++)
                {
                    var cell = wsPaper.Cell(9, c + 1);
                    cell.Value = headersGroup[c];
                    cell.Style.Font.Bold = true;
                    cell.Style.Font.FontColor = XLColor.White;
                    cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#2F5597");
                    cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                }

                string[] groups = ["Giáo viên", "Lớp", "Khác"];
                for (int g = 0; g < groups.Length; g++)
                {
                    int r = 10 + g;
                    wsPaper.Cell(r, 1).Value = groups[g];
                    if (hasJobs)
                    {
                        wsPaper.Cell(r, 2).FormulaA1 = $"COUNTIFS({rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsPaper.Cell(r, 3).FormulaA1 = $"SUMIFS({rA3}, {rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsPaper.Cell(r, 4).FormulaA1 = $"SUMIFS({rA4Reg}, {rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsPaper.Cell(r, 5).FormulaA1 = $"SUMIFS({rA4Cov}, {rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsPaper.Cell(r, 6).FormulaA1 = $"SUMIFS({rSheets}, {rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                        wsPaper.Cell(r, 7).FormulaA1 = $"SUMIFS({rAmt}, {rType}, A{r}, {rStat}, \"<>cancelled\", {rStat}, \"<>error\")";
                    }
                    else
                    {
                        for (int cNum = 2; cNum <= 7; cNum++) wsPaper.Cell(r, cNum).Value = 0;
                    }
                    for (int cNum = 2; cNum <= 6; cNum++) wsPaper.Cell(r, cNum).Style.NumberFormat.Format = "#,##0";
                    wsPaper.Cell(r, 7).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsPaper.Range(r, 1, r, headersGroup.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsPaper.Range(r, 1, r, headersGroup.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                }

                wsPaper.Cell(13, 1).Value = "TỔNG CỘNG";
                for (int cNum = 2; cNum <= 7; cNum++)
                {
                    string col = ColLetter(cNum);
                    wsPaper.Cell(13, cNum).FormulaA1 = $"SUM({col}10:{col}12)";
                    wsPaper.Cell(13, cNum).Style.NumberFormat.Format = cNum == 7 ? "#,##0 \"đ\"" : "#,##0";
                }
                var gTotRange = wsPaper.Range(13, 1, 13, headersGroup.Length);
                gTotRange.Style.Font.Bold = true;
                gTotRange.Style.Font.FontColor = totalFg;
                gTotRange.Style.Fill.BackgroundColor = totalBg;
                gTotRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                gTotRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                wsPaper.SheetView.FreezeRows(1);

                wsLog.Columns().AdjustToContents(8, 40);
                wsTeacher.Columns().AdjustToContents(10, 35);
                wsClass.Columns().AdjustToContents(10, 25);
                wsPaper.Columns().AdjustToContents(12, 32);

                wb.SaveAs(outputPath);

                if (isDefaultTarget)
                {
                    try { _repo.MarkSyncQueueSynced(); } catch { }
                }

                return (true, $"Đã xuất thành công file Excel tại: {outputPath}");
            }
            catch (Exception ex)
            {
                if (isDefaultTarget)
                {
                    try { _repo.MarkSyncQueueFailed(ex.Message); } catch { }
                }
                return (false, $"Lỗi xuất file Excel: {ex.Message}");
            }
        }
    }

    public (int Imported, string Message) ImportRequestersFromExcel(string excelPath, string type)
    {
        if (!File.Exists(excelPath))
            return (0, "Không tìm thấy file Excel.");

        try
        {
            using var wb = new XLWorkbook(excelPath);
            var ws = wb.Worksheets.First();
            int imported = 0;

            foreach (var row in ws.RowsUsed().Skip(1))
            {
                if (type == "class")
                {
                    string name = row.Cell(2).GetString().Trim();
                    if (string.IsNullOrWhiteSpace(name))
                        name = row.Cell(1).GetString().Trim();
                    if (string.IsNullOrWhiteSpace(name)) continue;

                    int? grade = int.TryParse(new string(row.Cell(1).GetString().Where(char.IsDigit).ToArray()), out int g) ? g : null;
                    int count = int.TryParse(row.Cell(3).GetString().Trim(), out int sc) ? Math.Max(0, sc) : 45;
                    string note = row.Cell(4).GetString().Trim();

                    _repo.UpsertRequester(new Requester
                    {
                        Name = name,
                        Type = "class",
                        Grade = grade,
                        StudentCount = count,
                        Note = note,
                        Active = 1
                    });
                    imported++;
                }
                else
                {
                    string name = row.Cell(1).GetString().Trim();
                    if (string.IsNullOrWhiteSpace(name)) continue;

                    string dept = row.Cell(2).GetString().Trim();
                    string note = row.Cell(3).GetString().Trim();

                    _repo.UpsertRequester(new Requester
                    {
                        Name = name,
                        Type = "teacher",
                        Department = string.IsNullOrEmpty(dept) ? null : dept,
                        Note = string.IsNullOrEmpty(note) ? null : note,
                        Active = 1
                    });
                    imported++;
                }
            }

            return (imported, $"Đã nhập thành công {imported} mục từ Excel.");
        }
        catch (Exception ex)
        {
            return (0, $"Lỗi đọc file Excel: {ex.Message}");
        }
    }

    public void ExportSampleTemplate(string outputPath, string type)
    {
        using var wb = new XLWorkbook();
        var ws = wb.Worksheets.Add(type == "class" ? "DanhSachLop" : "DanhSachGiaoVien");

        if (type == "class")
        {
            ws.Cell(1, 1).Value = "Khối";
            ws.Cell(1, 2).Value = "Tên lớp";
            ws.Cell(1, 3).Value = "Sĩ số";
            ws.Cell(1, 4).Value = "Ghi chú";
            ws.Cell(2, 1).Value = 10;
            ws.Cell(2, 2).Value = "10A1";
            ws.Cell(2, 3).Value = 45;
            ws.Cell(2, 4).Value = "Lớp chọn";
        }
        else
        {
            ws.Cell(1, 1).Value = "Họ và tên giáo viên";
            ws.Cell(1, 2).Value = "Tổ chuyên môn";
            ws.Cell(1, 3).Value = "Ghi chú";
            ws.Cell(2, 1).Value = "Nguyễn Thị Lan";
            ws.Cell(2, 2).Value = "Toán - Tin";
            ws.Cell(2, 3).Value = "GVCN 10A1";
        }

        ws.Row(1).Style.Font.Bold = true;
        ws.Columns().AdjustToContents();
        wb.SaveAs(outputPath);
    }
}
