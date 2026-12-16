using CommunityToolkit.Mvvm.ComponentModel;

namespace QuanLyInAn.Wpf.Models;

public partial class PrintQueueItem : ObservableObject
{
    public string FilePath { get; init; } = string.Empty;
    public string Title { get; init; } = string.Empty;
    public string FileType { get; init; } = string.Empty;
    public bool IsOfficeFile { get; init; }

    [ObservableProperty]
    private string _pdfPath = string.Empty;

    [ObservableProperty]
    private int _pageCount = 1;

    [ObservableProperty]
    private bool _isExactPageCount = true;

    [ObservableProperty]
    private string _detectedPaper = "A4";

    [ObservableProperty]
    private string _statusText = "Sẵn sàng";

    [ObservableProperty]
    private bool _isReady = true;

    [ObservableProperty]
    private bool _hasError;

    public bool HasPreviewPdf => !string.IsNullOrEmpty(PdfPath);
    public string PageBadge => $"{PageCount} trang";
}
