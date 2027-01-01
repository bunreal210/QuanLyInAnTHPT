using QuanLyInAn.Core.Helpers;

namespace QuanLyInAn.Tests;

public class TextHelperTests
{
    [Theory]
    [InlineData("CON.pdf", "_CON.pdf")]
    [InlineData("aux", "_aux")]
    [InlineData("LPT1.docx", "_LPT1.docx")]
    [InlineData("report.pdf... ", "report.pdf")]
    [InlineData("file... .pdf", "file.pdf")]
    [InlineData("abc\n\tdef.docx", "abc__def.docx")]
    [InlineData("   ...  ", "TaiLieu")]
    [InlineData("Đề:Toán*10?.pdf", "Đề_Toán_10_.pdf")]
    public void SanitizeFilename_HandlesWindowsEdgeCases(string input, string expected)
    {
        Assert.Equal(expected, TextHelper.SanitizeFilename(input));
    }

    [Fact]
    public void SanitizeFilename_UnaccentAndMaxLen_Work()
    {
        string result = TextHelper.SanitizeFilename("Đề kiểm tra học kỳ 1.pdf", unaccent: true, maxLen: 11);
        Assert.Equal("De kiem tra.pdf", result);
    }
}
