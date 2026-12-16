using ClosedXML.Excel;
using Dapper;
using QuanLyInAn.Core.Data;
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
                    "Tổng số tờ", "Máy in", "Khổ giấy", "Chế độ mặt", "Màu sắc", "Đơn giá (đ)",
                    "Thành tiền (đ)", "Miễn phí", "Lý do", "Trạng thái", "Thanh toán", "Ghi chú", "Đường dẫn file"
                ];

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

                int rowIdx = 2;
                foreach (var job in jobs)
                {
                    string reqType = job.RequesterType switch
                    {
                        "teacher" => "Giáo viên",
                        "class" => "Lớp",
                        _ => "Khác"
                    };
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
                    wsLog.Cell(rowIdx, 12).Value = job.Sheets;
                    wsLog.Cell(rowIdx, 13).Value = job.PrinterName ?? "";
                    wsLog.Cell(rowIdx, 14).Value = job.Paper;
                    wsLog.Cell(rowIdx, 15).Value = job.DuplexDisplay;
                    wsLog.Cell(rowIdx, 16).Value = job.Color == 1 ? "Màu" : "Đen trắng";
                    wsLog.Cell(rowIdx, 17).Value = job.UnitPrice;
                    wsLog.Cell(rowIdx, 18).Value = job.Amount;
                    wsLog.Cell(rowIdx, 19).Value = job.IsFree == 1 ? "Có" : "Không";
                    wsLog.Cell(rowIdx, 20).Value = job.OverrideReason ?? "";
                    wsLog.Cell(rowIdx, 21).Value = job.Status;
                    wsLog.Cell(rowIdx, 22).Value = job.PaidStatus == "paid" ? "Đã thu" : "Chưa thu";
                    wsLog.Cell(rowIdx, 23).Value = job.Note ?? "";
                    wsLog.Cell(rowIdx, 24).Value = job.SavedPath ?? "";

                    wsLog.Cell(rowIdx, 17).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsLog.Cell(rowIdx, 18).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    wsLog.Range(rowIdx, 1, rowIdx, headersLog.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    wsLog.Range(rowIdx, 1, rowIdx, headersLog.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    rowIdx++;
                }

                wsLog.SheetView.FreezeRows(1);
                wsLog.Range(1, 1, Math.Max(jobs.Count + 1, 1), headersLog.Length).SetAutoFilter();

                bool hasJobs = jobs.Count > 0;
                int lastRow = jobs.Count + 1;

                // ==================== SHEET 2: TỔNG HỢP GIÁO VIÊN ====================
                var wsTeacher = wb.Worksheets.Add("Tổng hợp Giáo viên");
                string[] headersTeacher = ["Mã GV", "Họ và tên giáo viên", "Tổ chuyên môn", "Tổng lượt in", "Tổng số tờ in", "Thành tiền (đ)", "Ghi chú"];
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
                        wsTeacher.Cell(tRow, 4).FormulaA1 = $"COUNTIFS('Nhật ký in'!$D$2:$D${lastRow}, B{tRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                        wsTeacher.Cell(tRow, 5).FormulaA1 = $"SUMIFS('Nhật ký in'!$L$2:$L${lastRow}, 'Nhật ký in'!$D$2:$D${lastRow}, B{tRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                        wsTeacher.Cell(tRow, 6).FormulaA1 = $"SUMIFS('Nhật ký in'!$R$2:$R${lastRow}, 'Nhật ký in'!$D$2:$D${lastRow}, B{tRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                    }
                    else
                    {
                        wsTeacher.Cell(tRow, 4).Value = 0;
                        wsTeacher.Cell(tRow, 5).Value = 0;
                        wsTeacher.Cell(tRow, 6).Value = 0;
                    }
                    wsTeacher.Cell(tRow, 7).Value = t.Note ?? "";
                    wsTeacher.Cell(tRow, 6).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    tRow++;
                }
                wsTeacher.SheetView.FreezeRows(1);

                // ==================== SHEET 3: TỔNG HỢP 42 LỚP ====================
                var wsClass = wb.Worksheets.Add("Tổng hợp 42 Lớp");
                string[] headersClass = ["Khối", "Lớp", "Tổng lượt in", "Tổng số tờ in", "Thành tiền (đ)"];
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
                        wsClass.Cell(cRow, 3).FormulaA1 = $"COUNTIFS('Nhật ký in'!$D$2:$D${lastRow}, B{cRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                        wsClass.Cell(cRow, 4).FormulaA1 = $"SUMIFS('Nhật ký in'!$L$2:$L${lastRow}, 'Nhật ký in'!$D$2:$D${lastRow}, B{cRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                        wsClass.Cell(cRow, 5).FormulaA1 = $"SUMIFS('Nhật ký in'!$R$2:$R${lastRow}, 'Nhật ký in'!$D$2:$D${lastRow}, B{cRow}, 'Nhật ký in'!$U$2:$U${lastRow}, \"<>cancelled\", 'Nhật ký in'!$U$2:$U${lastRow}, \"<>error\")";
                    }
                    else
                    {
                        wsClass.Cell(cRow, 3).Value = 0;
                        wsClass.Cell(cRow, 4).Value = 0;
                        wsClass.Cell(cRow, 5).Value = 0;
                    }
                    wsClass.Cell(cRow, 5).Style.NumberFormat.Format = "#,##0 \"đ\"";
                    cRow++;
                }
                wsClass.SheetView.FreezeRows(1);

                wsLog.Columns().AdjustToContents(8, 40);
                wsTeacher.Columns().AdjustToContents(10, 35);
                wsClass.Columns().AdjustToContents(10, 25);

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
                    int count = int.TryParse(row.Cell(3).GetString().Trim(), out int sc) ? sc : 45;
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
