using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace QuanLyInAn.Core.Services;

public sealed class ReceiptService
{
    static ReceiptService()
    {
        QuestPDF.Settings.License = LicenseType.Community;
        QuestPDF.Settings.UseSystemFonts = true;
    }

    public static string NumberToVietnameseWords(long n)
    {
        if (n == 0)
            return "Không đồng";

        string prefix = string.Empty;
        if (n < 0)
        {
            prefix = "Âm ";
            n = Math.Abs(n);
        }

        string[] units = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"];
        string[] scales = ["", "nghìn", "triệu", "tỷ"];

        static string ReadThreeDigits(int num, bool hasHigher, string[] uArr)
        {
            int h = num / 100;
            int t = (num % 100) / 10;
            int u = num % 10;
            var res = new List<string>();

            if (h > 0 || hasHigher)
                res.Add($"{uArr[h]} trăm");

            if (t > 1)
                res.Add($"{uArr[t]} mươi");
            else if (t == 1)
                res.Add("mười");
            else if (t == 0 && u > 0 && (h > 0 || hasHigher))
                res.Add("lẻ");

            if (t > 1 && u == 1)
                res.Add("mốt");
            else if (t > 0 && u == 5)
                res.Add("lăm");
            else if (u > 0)
                res.Add(uArr[u]);

            return string.Join(" ", res);
        }

        var parts = new List<string>();
        int scaleIdx = 0;
        long temp = n;

        while (temp > 0)
        {
            int chunk = (int)(temp % 1000);
            string scaleStr;
            if (scaleIdx == 0)
            {
                scaleStr = "";
            }
            else if (scaleIdx % 3 == 0)
            {
                scaleStr = string.Join(" ", Enumerable.Repeat("tỷ", scaleIdx / 3));
            }
            else
            {
                string baseScale = scales[scaleIdx % 3];
                string tyRepeat = string.Join(" ", Enumerable.Repeat("tỷ", scaleIdx / 3));
                scaleStr = $"{baseScale} {tyRepeat}".Trim();
            }

            if (chunk > 0)
            {
                string chunkStr = ReadThreeDigits(chunk, temp >= 1000, units);
                parts.Add($"{chunkStr} {scaleStr}".Trim());
            }
            else if (scaleIdx > 0 && scaleIdx % 3 == 0 && temp >= 1000)
            {
                parts.Add("tỷ");
            }

            temp /= 1000;
            scaleIdx++;
        }

        parts.Reverse();
        string words = string.Join(" ", parts).Trim();
        if (string.IsNullOrEmpty(words))
            return "Không đồng";

        if (!string.IsNullOrEmpty(prefix))
            return $"{prefix}{words} đồng";

        return char.ToUpper(words[0]) + words[1..] + " đồng";
    }

    public string GenerateReceiptPdf(
        string requesterName,
        string requesterType,
        string? departmentOrGrade,
        IReadOnlyList<PrintJob> jobs,
        string outputPdfPath,
        string schoolName = "TRƯỜNG THPT BẮC ĐÔNG QUAN")
    {
        string? outDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
        if (!string.IsNullOrEmpty(outDir))
            Directory.CreateDirectory(outDir);

        string typeVn = requesterType switch
        {
            "teacher" => "Giáo viên",
            "class" => "Lớp",
            _ => "Khác"
        };

        long totalA3 = 0;
        long totalA4Regular = 0;
        long totalA4Cover = 0;
        long totalSheets = 0;
        double totalAmount = 0;
        var resolvedBreakdowns = new List<(int A3, int A4Reg, int A4Cov)>(jobs.Count);
        foreach (var j in jobs)
        {
            var bd = PaperBreakdownHelper.ResolveJobPaperBreakdown(j);
            resolvedBreakdowns.Add(bd);
            totalA3 += bd.SheetsA3;
            totalA4Regular += bd.SheetsA4Regular;
            totalA4Cover += bd.SheetsA4Cover;
            totalSheets += j.Sheets;
            totalAmount += j.Amount;
        }
        string amountWords = NumberToVietnameseWords((long)Math.Round(totalAmount));
        string nowStr = DateTime.Now.ToString("'Ngày' dd 'tháng' MM 'năm' yyyy - HH:mm");

        Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.Margin(30);
                page.DefaultTextStyle(x => x.FontFamily("Segoe UI").FontSize(9.5f).FontColor(Colors.Black));

                page.Content().Column(col =>
                {
                    col.Spacing(8);

                    // Quốc hiệu & Tên trường
                    col.Item().Row(row =>
                    {
                        row.RelativeItem().Column(c =>
                        {
                            c.Item().Text("SỞ GIÁO DỤC VÀ ĐÀO TẠO").FontSize(9.5f).FontColor(Colors.Grey.Darken2);
                            c.Item().Text(schoolName.ToUpperInvariant()).FontSize(10.5f).Bold().FontColor("#1D4ED8");
                            c.Item().Width(170).LineHorizontal(1).LineColor("#1D4ED8");
                        });

                        row.RelativeItem().AlignRight().Column(c =>
                        {
                            c.Item().AlignCenter().Text("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM").FontSize(9.5f).Bold();
                            c.Item().AlignCenter().Text("Độc lập - Tự do - Hạnh phúc").FontSize(9.5f);
                            c.Item().AlignCenter().Width(150).LineHorizontal(1).LineColor(Colors.Grey.Medium);
                        });
                    });

                    col.Item().PaddingTop(8).AlignCenter().Text("BẢNG KÊ & PHIẾU XÁC NHẬN THANH TOÁN IN ẤN")
                        .FontSize(13.5f).Bold().FontColor("#1E3A8A");
                    col.Item().AlignCenter().Text($"({nowStr})").FontSize(8.5f).FontColor(Colors.Grey.Darken1);

                    // Thông tin đối tượng
                    col.Item().PaddingTop(6).Row(row =>
                    {
                        row.RelativeItem(2).Text($"Đối tượng thanh toán: {requesterName} ({typeVn})").Bold();
                        if (!string.IsNullOrWhiteSpace(departmentOrGrade))
                            row.RelativeItem(1).AlignRight().Text($"Tổ / Khối: {departmentOrGrade}");
                    });
                    col.Item().Text("Bộ phận thực hiện: Văn phòng In ấn - Thiết bị nhà trường").FontColor(Colors.Grey.Darken2);

                    // Bảng kê
                    col.Item().PaddingTop(6).Table(table =>
                    {
                        table.ColumnsDefinition(columns =>
                        {
                            columns.ConstantColumn(26);
                            columns.ConstantColumn(78);
                            columns.RelativeColumn();
                            columns.ConstantColumn(30);
                            columns.ConstantColumn(30);
                            columns.ConstantColumn(36);
                            columns.ConstantColumn(52);
                            columns.ConstantColumn(42);
                            columns.ConstantColumn(42);
                            columns.ConstantColumn(68);
                        });

                        table.Header(header =>
                        {
                            string[] headers = ["STT", "Thời gian", "Tên tài liệu / Đề thi", "Tr.", "Bản", "A3", "A4 thường", "A4 bìa", "Tổng tờ", "Thành tiền"];
                            foreach (string h in headers)
                            {
                                header.Cell().Background("#EBF2FE").Border(0.5f).BorderColor("#93C5FD")
                                    .Padding(4).Text(h).Bold().FontSize(7.8f).FontColor("#1E3A8A");
                            }
                        });

                        for (int i = 0; i < jobs.Count; i++)
                        {
                            var job = jobs[i];
                            var bd = resolvedBreakdowns[i];
                            string bg = i % 2 == 1 ? "#F8FAFC" : "#FFFFFF";
                            string dt = job.CreatedAt.Length >= 16 ? job.CreatedAt[..16] : job.CreatedAt;

                            void Cell(string text, bool alignRight = false)
                            {
                                var cell = table.Cell().Background(bg).Border(0.5f).BorderColor("#E2E8F0").Padding(3.5f);
                                if (alignRight) cell.AlignRight().Text(text).FontSize(7.8f);
                                else cell.Text(text).FontSize(7.8f);
                            }

                            Cell((i + 1).ToString());
                            Cell(dt);
                            Cell(job.Title);
                            Cell(job.Pages.ToString(), true);
                            Cell(job.Copies.ToString(), true);
                            Cell(bd.A3.ToString("N0"), true);
                            Cell(bd.A4Reg.ToString("N0"), true);
                            Cell(bd.A4Cov.ToString("N0"), true);
                            Cell(job.Sheets.ToString("N0"), true);
                            Cell($"{job.Amount:N0} đ", true);
                        }

                        // Tổng cộng
                        table.Cell().ColumnSpan(5).Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).Text($"TỔNG CỘNG ({jobs.Count} lượt):").Bold().FontSize(8.2f).FontColor("#1E3A8A");
                        table.Cell().Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).AlignRight().Text($"{totalA3:N0}").Bold().FontSize(8f).FontColor("#B45309");
                        table.Cell().Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).AlignRight().Text($"{totalA4Regular:N0}").Bold().FontSize(8f).FontColor("#1E3A8A");
                        table.Cell().Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).AlignRight().Text($"{totalA4Cover:N0}").Bold().FontSize(8f).FontColor("#7C3AED");
                        table.Cell().Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).AlignRight().Text($"{totalSheets:N0}").Bold().FontSize(8f).FontColor("#1E3A8A");
                        table.Cell().Background("#EFF6FF").Border(0.5f).BorderColor("#3B82F6")
                            .Padding(4.5f).AlignRight().Text($"{totalAmount:N0} đ").Bold().FontSize(8.2f).FontColor("#B91C1C");
                    });

                    col.Item().PaddingTop(4)
                        .Text($"Chi tiết giấy in: A3: {totalA3:N0} tờ  |  A4 thường: {totalA4Regular:N0} tờ  |  A4 bìa: {totalA4Cover:N0} tờ  |  Tổng cộng: {totalSheets:N0} tờ")
                        .Bold().FontSize(8.8f).FontColor("#1E3A8A");

                    col.Item().PaddingTop(2).Text($"Số tiền viết bằng chữ: {amountWords}").Bold();

                    // Chữ ký 3 bên
                    col.Item().PaddingTop(24).Row(row =>
                    {
                        void SignBox(string title, string sub)
                        {
                            row.RelativeItem().Column(c =>
                            {
                                c.Item().AlignCenter().Text(title).Bold().FontSize(9.5f);
                                c.Item().AlignCenter().Text(sub).FontSize(8f).FontColor(Colors.Grey.Darken1);
                            });
                        }

                        SignBox("NGƯỜI NỘP TIỀN", "(Ký và ghi rõ họ tên)");
                        SignBox("NGƯỜI LẬP PHIẾU", "(Ký và ghi rõ họ tên)");
                        SignBox("PHỤ TRÁCH THỦ QUỸ / IN ẤN", "(Xác nhận đã thu)");
                    });
                });
            });
        }).GeneratePdf(outputPdfPath);

        return outputPdfPath;
    }
}
