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
    public void ExportFullExcel_CreatesThreeSheetsWithSumifsFormulas()
    {
        var teacher = _repo.UpsertRequester(new Requester { Name = "Nguyễn Văn A", Type = "teacher", Department = "Vật Lý" });
        _repo.InsertPrintJob(new PrintJob
        {
            RequesterId = teacher.Id,
            Title = "Đề thi Lý 11",
            FileType = "pdf",
            Pages = 4,
            Copies = 40,
            Sheets = 80,
            UnitPrice = 350,
            Amount = 28000,
            Status = "printed"
        }, emitSyncEvent: false);

        string xlsxPath = Path.Combine(_tempDir, "TongHopInAn.xlsx");
        var (ok, msg) = _excel.ExportFullExcel(xlsxPath);

        Assert.True(ok, msg);
        Assert.True(File.Exists(xlsxPath));

        using var wb = new XLWorkbook(xlsxPath);
        Assert.Equal(3, wb.Worksheets.Count);
        Assert.True(wb.Worksheets.Contains("Nhật ký in"));
        Assert.True(wb.Worksheets.Contains("Tổng hợp Giáo viên"));
        Assert.True(wb.Worksheets.Contains("Tổng hợp 42 Lớp"));

        var wsTeacher = wb.Worksheet("Tổng hợp Giáo viên");
        string formula = wsTeacher.Cell(2, 6).FormulaA1;
        Assert.Contains("SUMIFS", formula);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
