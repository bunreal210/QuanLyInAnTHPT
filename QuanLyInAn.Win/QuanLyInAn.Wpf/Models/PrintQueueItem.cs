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
    [NotifyPropertyChangedFor(nameof(DisplayLine))]
    private int _pageCount = 1;

    [ObservableProperty]
    private bool _isExactPageCount = true;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(DisplayLine))]
    private string _detectedPaper = "A4";

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(DisplayLine))]
    private string _statusText = "Đang chuẩn bị...";

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(DisplayLine))]
    private bool _isReady;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(DisplayLine))]
    private bool _hasError;

    public PrintConfigModel? SavedConfig { get; set; }

    public string DisplayLine => IsReady
        ? $"✅ {Title} ({PageCount} trang - {DetectedPaper})"
        : (HasError ? $"❌ {Title} - {StatusText}" : $"⏳ {Title} - {StatusText}");
}
