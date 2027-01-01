namespace QuanLyInAn.Wpf.Models;

public sealed class PrintConfigModel
{
    public string PrinterName { get; set; } = string.Empty;
    public string OriginalPaper { get; set; } = "auto";
    public string Paper { get; set; } = "A4";
    public int PaperCode { get; set; }
    public bool FitToPaper { get; set; } = true;
    public string ScaleMode { get; set; } = "fit";
    public int ScalePercent { get; set; } = 100;
    public int Color { get; set; }
    public int Duplex { get; set; } = 1;
    public int Copies { get; set; } = 1;
    public bool Collate { get; set; } = true;
    public string LayoutMode { get; set; } = "standard";
    public int Staple { get; set; }
    public int CoverMode { get; set; }
    public string Tray { get; set; } = "auto";
    public int TrayCode { get; set; }
    public int CoverTrayCode { get; set; }
    public int CoverDuplex { get; set; }
    public int MediaType { get; set; }
    public int ResolutionDpi { get; set; }
    public string Orientation { get; set; } = "auto";
    public string PageRange { get; set; } = string.Empty;
    public string PrintEngine { get; set; } = "gdi";
    public byte[]? DevModeBytes { get; set; }
    public string DevModeB64 { get; set; } = string.Empty;
    public string DriverSummary { get; set; } = string.Empty;

    public PrintConfigModel Clone() => new()
    {
        PrinterName = PrinterName,
        OriginalPaper = OriginalPaper,
        Paper = Paper,
        PaperCode = PaperCode,
        FitToPaper = FitToPaper,
        ScaleMode = ScaleMode,
        ScalePercent = ScalePercent,
        Color = Color,
        Duplex = Duplex,
        Copies = Copies,
        Collate = Collate,
        LayoutMode = LayoutMode,
        Staple = Staple,
        CoverMode = CoverMode,
        Tray = Tray,
        TrayCode = TrayCode,
        CoverTrayCode = CoverTrayCode,
        CoverDuplex = CoverDuplex,
        MediaType = MediaType,
        ResolutionDpi = ResolutionDpi,
        Orientation = Orientation,
        PageRange = PageRange,
        PrintEngine = PrintEngine,
        DevModeBytes = DevModeBytes != null ? (byte[])DevModeBytes.Clone() : null,
        DevModeB64 = DevModeB64,
        DriverSummary = DriverSummary
    };
}
