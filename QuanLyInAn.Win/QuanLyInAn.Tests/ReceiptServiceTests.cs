using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class ReceiptServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly ReceiptService _receipt = new();

    public ReceiptServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_rcpt_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    [Theory]
    [InlineData(0, "Không đồng")]
    [InlineData(15000, "Mười lăm nghìn đồng")]
    [InlineData(105000, "Một trăm lẻ năm nghìn đồng")]
    [InlineData(1250000, "Một triệu hai trăm năm mươi nghìn đồng")]
    [InlineData(-5000, "Âm năm nghìn đồng")]
    public void NumberToVietnameseWords_FormatsAccurately(long amount, string expected)
    {
        Assert.Equal(expected, ReceiptService.NumberToVietnameseWords(amount));
    }

    [Fact]
    public void GenerateReceiptPdf_CreatesValidPdfFile()
    {
        string outPdf = Path.Combine(_tempDir, "PhieuThu.pdf");
        var jobs = new List<PrintJob>
        {
            new() { CreatedAt = "2026-12-16 08:15:00", Title = "Đề kiểm tra Toán 10", Pages = 4, Copies = 45, Sheets = 90, Amount = 31500 },
            new() { CreatedAt = "2026-12-16 09:20:00", Title = "Phiếu học tập", Pages = 2, Copies = 45, Sheets = 45, Amount = 15750 }
        };

        _receipt.GenerateReceiptPdf("Nguyễn Thị Lan", "teacher", "Toán - Tin", jobs, outPdf);

        Assert.True(File.Exists(outPdf));
        Assert.True(new FileInfo(outPdf).Length > 1000);
        Assert.Equal(1, new PdfProcessingService().GetPageCount(outPdf));
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
