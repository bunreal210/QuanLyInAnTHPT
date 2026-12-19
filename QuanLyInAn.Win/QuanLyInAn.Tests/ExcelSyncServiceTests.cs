using ClosedXML.Excel;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class ExcelSyncServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly Repository _repo;
    private readonly ExcelSyncService _excel;

    public ExcelSyncServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_xls_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        var db = new DatabaseService(Path.Combine(_tempDir, "test.db"));
        db.Initialize();
        _repo = new Repository(db);
        _repo.SetSetting("storage_dir", _tempDir);
        var storage = new StorageService(_repo);
        _excel = new ExcelSyncService(db, _repo, storage);
    }

    [Fact]
    public void ExportFullExcel_CreatesFourSheetsWithPaperBreakdownFormulas()
    {
        var teacher = _repo.UpsertRequester(new Requester { Name = "Nguyễn Văn A", Type = "teacher", Department = "Vật Lý" });
        _repo.InsertPrintJob(new PrintJob
        {
            RequesterId = teacher.Id,
            Title = "Đề thi Lý 11",
            FileType = "pdf",
            Pages = 11,
            Copies = 10,
            Sheets = 60,
            Paper = "A4",
            Duplex = 1,
            CoverMode = 1,
            UnitPrice = 350,
            Amount = 21000,
            Status = "printed"
        }, emitSyncEvent: false);

        string xlsxPath = Path.Combine(_tempDir, "TongHopInAn.xlsx");
        var (ok, msg) = _excel.ExportFullExcel(xlsxPath);

        Assert.True(ok, msg);
        Assert.True(File.Exists(xlsxPath));

        using var wb = new XLWorkbook(xlsxPath);
        Assert.Equal(4, wb.Worksheets.Count);
        Assert.True(wb.Worksheets.Contains("Nhật ký in"));
        Assert.True(wb.Worksheets.Contains("Tổng hợp Giáo viên"));
        Assert.True(wb.Worksheets.Contains("Tổng hợp 42 Lớp"));
        Assert.True(wb.Worksheets.Contains("Tổng hợp theo loại giấy"));

        var wsLog = wb.Worksheet("Nhật ký in");
        Assert.Equal(0, wsLog.Cell(2, 12).GetValue<int>());  // Tờ A3
        Assert.Equal(50, wsLog.Cell(2, 13).GetValue<int>()); // Tờ A4 thường
        Assert.Equal(10, wsLog.Cell(2, 14).GetValue<int>()); // Tờ A4 bìa

        var wsTeacher = wb.Worksheet("Tổng hợp Giáo viên");
        Assert.Contains("SUMIFS", wsTeacher.Cell(2, 5).FormulaA1); // Tờ A3
        Assert.Contains("SUMIFS", wsTeacher.Cell(2, 6).FormulaA1); // Tờ A4 thường
        Assert.Contains("SUMIFS", wsTeacher.Cell(2, 7).FormulaA1); // Tờ A4 bìa
        Assert.Contains("SUMIFS", wsTeacher.Cell(2, 9).FormulaA1); // Thành tiền

        var wsClass = wb.Worksheet("Tổng hợp 42 Lớp");
        Assert.Contains("SUMPRODUCT", wsClass.Cell(2, 4).FormulaA1);
        Assert.Contains("SUMPRODUCT", wsClass.Cell(2, 5).FormulaA1);
        Assert.Contains("SUMPRODUCT", wsClass.Cell(2, 6).FormulaA1);

        var wsPaper = wb.Worksheet("Tổng hợp theo loại giấy");
        Assert.Equal("Giấy A3", wsPaper.Cell(2, 1).GetString());
        Assert.Equal("Giấy A4 thường", wsPaper.Cell(3, 1).GetString());
        Assert.Equal("Giấy A4 bìa", wsPaper.Cell(4, 1).GetString());
        Assert.Contains("SUMIFS", wsPaper.Cell(2, 2).FormulaA1);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
