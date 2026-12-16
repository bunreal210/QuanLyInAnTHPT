namespace QuanLyInAn.Core.Models;

public class Requester
{
    public long Id { get; set; }
    public string SyncUuid { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public string Type { get; set; } = "teacher"; // teacher, class, other
    public string? Department { get; set; }
    public int? Grade { get; set; }
    public int StudentCount { get; set; }
    public string? Note { get; set; }
    public int Active { get; set; } = 1;
    public string? CreatedAt { get; set; }
    public string? UpdatedAt { get; set; }

    // Computed search helpers (not in DB)
    public string NameClean { get; set; } = string.Empty;
    public string DeptClean { get; set; } = string.Empty;

    public string TypeDisplay => Type switch
    {
        "teacher" => "Giáo viên",
        "class" => "Lớp",
        _ => "Khác"
    };

    public string SubInfo => Type switch
    {
        "class" => StudentCount > 0 ? $"Sĩ số: {StudentCount}" : (Grade.HasValue ? $"Khối {Grade}" : "Lớp"),
        "teacher" => Department ?? "Giáo viên",
        _ => Note ?? "Khác"
    };
}

public class PrinterRecord
{
    public long Id { get; set; }
    public string WindowsName { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public string? DriverName { get; set; }
    public string? PortName { get; set; }
    public int ColorSupported { get; set; }
    public int DuplexSupported { get; set; } = 1;
    public string Papers { get; set; } = "A4,A3";
    public string? DefaultDevmodeB64 { get; set; }
    public string? Note { get; set; }
    public int Active { get; set; } = 1;
}

public class WindowsPrinterInfo
{
    public string WindowsName { get; set; } = string.Empty;
    public string DisplayName { get; set; } = string.Empty;
    public bool IsDefault { get; set; }
    public bool SupportsColor { get; set; }
    public bool SupportsDuplex { get; set; } = true;
    public string DriverName { get; set; } = string.Empty;
    public string PortName { get; set; } = string.Empty;
    public string Comment { get; set; } = string.Empty;
}

public class PriceRule
{
    public long Id { get; set; }
    public string SyncUuid { get; set; } = Guid.NewGuid().ToString("N");
    public long? PrinterId { get; set; }
    public string Paper { get; set; } = "A4";
    public int Color { get; set; }
    public int Duplex { get; set; } = 1;
    public double PricePerUnit { get; set; } = 250.0;
    public string UnitType { get; set; } = "sheet";
    public string? EffectiveFrom { get; set; }
    public string? UpdatedAt { get; set; }

    public string ColorDisplay => Color == 1 ? "In màu" : "Đen trắng";
    public string DuplexDisplay => Duplex == 1 ? "2 mặt" : "1 mặt";
    public string UnitDisplay => UnitType == "page" ? "đ/mặt" : "đ/tờ";
}

public class Preset
{
    public long Id { get; set; }
    public string SyncUuid { get; set; } = Guid.NewGuid().ToString("N");
    public string Name { get; set; } = string.Empty;
    public long? PrinterId { get; set; }
    public string? PrinterName { get; set; }
    public string OriginalPaper { get; set; } = "auto";
    public string Paper { get; set; } = "A4";
    public int PaperCode { get; set; }
    public int FitToPaper { get; set; } = 1;
    public int Duplex { get; set; } = 1;
    public int Color { get; set; }
    public string LayoutMode { get; set; } = "standard";
    public int Staple { get; set; }
    public int CoverMode { get; set; }
    public string Tray { get; set; } = "auto";
    public int TrayCode { get; set; }
    public int MediaType { get; set; }
    public int ResolutionDpi { get; set; }
    public int CollateCopies { get; set; } = 1;
    public string ScaleMode { get; set; } = "fit";
    public int ScalePercent { get; set; } = 100;
    public int Copies { get; set; } = 1;
    public string Orientation { get; set; } = "auto";
    public string? DevmodeB64 { get; set; }
    public string? DriverSummary { get; set; }
    public string? Note { get; set; }
    public string? UpdatedAt { get; set; }
}

public class PrintJob
{
    public long Id { get; set; }
    public string SyncUuid { get; set; } = Guid.NewGuid().ToString("N");
    public string CreatedAt { get; set; } = string.Empty;
    public string? UpdatedAt { get; set; }
    public string? UpdatedByMachine { get; set; }
    public string? MachineName { get; set; }
    public long? RequesterId { get; set; }
    public string? RequesterName { get; set; }
    public string? RequesterType { get; set; }
    public long? PayerId { get; set; }
    public string? RelatedClasses { get; set; }
    public string Title { get; set; } = string.Empty;
    public string FileType { get; set; } = string.Empty;
    public string? OriginalFilePath { get; set; }
    public int Pages { get; set; } = 1;
    public string? PageRange { get; set; }
    public int Copies { get; set; } = 1;
    public int Sheets { get; set; } = 1;
    public long? PrinterId { get; set; }
    public string? PrinterName { get; set; }
    public string OriginalPaper { get; set; } = "auto";
    public string Paper { get; set; } = "A4";
    public int Duplex { get; set; } = 1;
    public int Color { get; set; }
    public string LayoutMode { get; set; } = "standard";
    public int Staple { get; set; }
    public int CoverMode { get; set; }
    public string Tray { get; set; } = "auto";
    public string? MediaType { get; set; }
    public int ResolutionDpi { get; set; }
    public string Orientation { get; set; } = "auto";
    public int CollateCopies { get; set; } = 1;
    public string ScaleMode { get; set; } = "fit";
    public string PrintEngine { get; set; } = "sumatra";
    public string? DriverSummary { get; set; }
    public double UnitPrice { get; set; }
    public double Amount { get; set; }
    public double? AmountOverride { get; set; }
    public int IsFree { get; set; }
    public string? OverrideReason { get; set; }
    public string? SavedPath { get; set; }
    public string? PdfPath { get; set; }
    public string Status { get; set; } = "printed"; // pending, printed, error, cancelled
    public string? ErrorMessage { get; set; }
    public string PaidStatus { get; set; } = "unpaid"; // unpaid, paid
    public string? PaidAt { get; set; }
    public string? Note { get; set; }

    public string PaidDisplay => PaidStatus == "paid" ? "Đã thu" : (IsFree == 1 ? "Miễn phí" : "Chưa thu");
    public string StatusDisplay => Status switch
    {
        "printed" => "Đã in",
        "cancelled" => "Đã hủy",
        "error" => "Lỗi",
        _ => "Chờ in"
    };
    public string DuplexDisplay => Duplex switch
    {
        0 => "1 mặt",
        1 => "2 mặt (dài)",
        2 => "2 mặt (ngắn)",
        3 => "Đóng sách",
        _ => "1 mặt"
    };
}

public class CostCalculationResult
{
    public int PagesPerCopy { get; set; }
    public int Copies { get; set; }
    public int SheetsPerCopy { get; set; }
    public int SidesPerCopy { get; set; }
    public int TotalSheets { get; set; }
    public int TotalSides { get; set; }
    public int TotalPages { get; set; }
    public double UnitPrice { get; set; }
    public double Amount { get; set; }
    public string UnitType { get; set; } = "sheet";
    public string Paper { get; set; } = "A4";
}

public class DashboardSummary
{
    public int TodayJobs { get; set; }
    public int TodaySheets { get; set; }
    public double TodayAmount { get; set; }
    public double UnpaidAmount { get; set; }
    public int UnpaidJobs { get; set; }
    public double PaidAmount { get; set; }
}

public class RequesterReportRow
{
    public long Id { get; set; }
    public string Name { get; set; } = string.Empty;
    public string Type { get; set; } = "teacher";
    public string? Department { get; set; }
    public int? Grade { get; set; }
    public int JobCount { get; set; }
    public int TotalSheets { get; set; }
    public double TotalAmount { get; set; }
    public double PaidAmount { get; set; }
    public double DebtAmount { get; set; }

    public string TypeDisplay => Type switch
    {
        "teacher" => "Giáo viên",
        "class" => "Lớp",
        _ => "Khác"
    };

    public string DeptOrGrade => Type == "class" && Grade.HasValue ? $"Khối {Grade}" : (Department ?? "");
}

public class SyncEvent
{
    public string EventId { get; set; } = Guid.NewGuid().ToString("N");
    public string EventType { get; set; } = string.Empty; // job.upsert, job.payment_status, requester.upsert, price_rule.upsert
    public string SourceMachine { get; set; } = Environment.MachineName;
    public string CreatedAtUtc { get; set; } = DateTime.UtcNow.ToString("O");
    public RequesterSyncDto? Requester { get; set; }
    public PrintJobSyncDto? Job { get; set; }
    public JobPaymentSyncDto? Payment { get; set; }
    public PriceRuleSyncDto? PriceRule { get; set; }
}

public class RequesterSyncDto
{
    public string SyncUuid { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string Type { get; set; } = "teacher";
    public string? Department { get; set; }
    public int? Grade { get; set; }
    public int StudentCount { get; set; }
    public string? Note { get; set; }
    public int Active { get; set; } = 1;
    public string UpdatedAtUtc { get; set; } = DateTime.UtcNow.ToString("O");
}

public class PrintJobSyncDto
{
    public string SyncUuid { get; set; } = string.Empty;
    public string CreatedAt { get; set; } = string.Empty;
    public string UpdatedAtUtc { get; set; } = DateTime.UtcNow.ToString("O");
    public string? MachineName { get; set; }
    public string? UpdatedByMachine { get; set; }
    public string? RequesterSyncUuid { get; set; }
    public string? RequesterName { get; set; }
    public string? RequesterType { get; set; }
    public string? RelatedClasses { get; set; }
    public string Title { get; set; } = string.Empty;
    public string FileType { get; set; } = string.Empty;
    public string? OriginalFilePath { get; set; }
    public int Pages { get; set; }
    public string? PageRange { get; set; }
    public int Copies { get; set; }
    public int Sheets { get; set; }
    public string? PrinterName { get; set; }
    public string OriginalPaper { get; set; } = "auto";
    public string Paper { get; set; } = "A4";
    public int Duplex { get; set; }
    public int Color { get; set; }
    public string LayoutMode { get; set; } = "standard";
    public int Staple { get; set; }
    public int CoverMode { get; set; }
    public string Tray { get; set; } = "auto";
    public string Orientation { get; set; } = "auto";
    public double UnitPrice { get; set; }
    public double Amount { get; set; }
    public double? AmountOverride { get; set; }
    public int IsFree { get; set; }
    public string? OverrideReason { get; set; }
    public string? SavedPath { get; set; }
    public string? PdfPath { get; set; }
    public string Status { get; set; } = "printed";
    public string PaidStatus { get; set; } = "unpaid";
    public string? PaidAt { get; set; }
    public string? Note { get; set; }
}

public class JobPaymentSyncDto
{
    public string JobSyncUuid { get; set; } = string.Empty;
    public string Status { get; set; } = "printed";
    public string PaidStatus { get; set; } = "unpaid";
    public string? PaidAt { get; set; }
    public string UpdatedAtUtc { get; set; } = DateTime.UtcNow.ToString("O");
    public string UpdatedByMachine { get; set; } = Environment.MachineName;
}

public class PriceRuleSyncDto
{
    public string SyncUuid { get; set; } = string.Empty;
    public string Paper { get; set; } = "A4";
    public int Color { get; set; }
    public int Duplex { get; set; }
    public double PricePerUnit { get; set; }
    public string UnitType { get; set; } = "sheet";
    public string UpdatedAtUtc { get; set; } = DateTime.UtcNow.ToString("O");
}
