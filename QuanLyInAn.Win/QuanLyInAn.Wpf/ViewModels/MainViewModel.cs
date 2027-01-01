using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.Models;
using QuanLyInAn.Wpf.Windows;

namespace QuanLyInAn.Wpf.ViewModels;

public partial class MainViewModel : ObservableObject
{
    private readonly DatabaseService _db;
    private readonly Repository _repo;
    private readonly PricingService _pricing;
    private readonly StorageService _storage;
    private readonly PdfProcessingService _pdf;
    private readonly WinDriverService _winDriver;
    private readonly FastDocumentInspector _inspector;
    private readonly DocumentConverterService _converter;
    private readonly Win32PrintService _printer;
    private readonly ReceiptService _receipt;
    private readonly ExcelSyncService _excel;
    private readonly ReportService _reports;
    private readonly BackupService _backup;
    private readonly DeltaSyncService _deltaSync;

    private PrinterCapabilities _currentDriverCaps = new();
    private byte[]? _currentDevModeBytes;
    private string _currentPrinterForDevMode = string.Empty;
    private CancellationTokenSource? _batchCts;
    private bool _suppressUiSync;

    public MainViewModel(
        DatabaseService db,
        Repository repo,
        PricingService pricing,
        StorageService storage,
        PdfProcessingService pdf,
        WinDriverService winDriver,
        FastDocumentInspector inspector,
        DocumentConverterService converter,
        Win32PrintService printer,
        ReceiptService receipt,
        ExcelSyncService excel,
        ReportService reports,
        BackupService backup,
        DeltaSyncService deltaSync)
    {
        _db = db;
        _repo = repo;
        _pricing = pricing;
        _storage = storage;
        _pdf = pdf;
        _winDriver = winDriver;
        _inspector = inspector;
        _converter = converter;
        _printer = printer;
        _receipt = receipt;
        _excel = excel;
        _reports = reports;
        _backup = backup;
        _deltaSync = deltaSync;

        _deltaSync.SyncActivityLogged += msg => RunOnUi(() => AddSyncLog(msg));
        _deltaSync.RemoteChangesApplied += count => RunOnUi(() =>
        {
            StatusMessage = $"☁️ Đã nhận {count} thay đổi đồng bộ mới từ máy khác.";
            RefreshAllDataAfterSync();
        });

        LoadInitialData();
    }

    public Repository Repo => _repo;
    public WinDriverService WinDriver => _winDriver;
    public Win32PrintService PrintService => _printer;
    public PdfProcessingService PdfService => _pdf;

    // ==================== HEADER & STATUS ====================
    public string MachineNameDisplay => DatabaseService.MachineName;
    public string StatusBarInfo => $"Quản lý in ấn v2.0 (Native .NET 8) | Tác giả: Phạm Công Vinh (THPT Bắc Đông Quan) | Máy tính: {DatabaseService.MachineName}";
    public string DatabasePathDisplay => _db.DatabasePath;

    [ObservableProperty]
    private string _statusMessage = "Sẵn sàng - Kéo thả file vào hàng đợi để bắt đầu.";

    [ObservableProperty]
    private string _syncBadgeText = "☁️ Đồng bộ: Chưa cấu hình";

    [ObservableProperty]
    private bool _isBusy;

    [ObservableProperty]
    private bool _isBatchPrinting;

    [ObservableProperty]
    private int _batchProgress;

    [ObservableProperty]
    private int _queueConvertProgress;

    [ObservableProperty]
    private bool _isConvertingQueue;

    // ==================== TAB 1: IN ẤN & HÀNG ĐỢI ====================
    public ObservableCollection<PrintQueueItem> QueueItems { get; } = [];
    public ObservableCollection<WindowsPrinterInfo> Printers { get; } = [];
    public ObservableCollection<Requester> FilteredRequesters { get; } = [];
    public ObservableCollection<Requester> RecentRequesters { get; } = [];
    public ObservableCollection<Preset> Presets { get; } = [];

    public ObservableCollection<DriverPaperInfo> DriverPapers { get; } = [];
    public ObservableCollection<DriverBinInfo> DriverBins { get; } = [];
    public ObservableCollection<DriverBinInfo> CoverBins { get; } = [];
    public ObservableCollection<DriverMediaTypeInfo> DriverMediaTypes { get; } = [];
    public ObservableCollection<DriverResolutionInfo> DriverResolutions { get; } = [];

    [ObservableProperty]
    private PrintQueueItem? _selectedQueueItem;

    [ObservableProperty]
    private WindowsPrinterInfo? _selectedPrinter;

    [ObservableProperty]
    private Preset? _selectedPreset;

    [ObservableProperty]
    private DriverPaperInfo? _selectedDriverPaper;

    [ObservableProperty]
    private DriverBinInfo? _selectedDriverBin;

    [ObservableProperty]
    private DriverBinInfo? _selectedCoverBin;

    [ObservableProperty]
    private DriverMediaTypeInfo? _selectedMediaType;

    [ObservableProperty]
    private DriverResolutionInfo? _selectedResolution;

    [ObservableProperty]
    private string _requesterSearchText = string.Empty;

    [ObservableProperty]
    private Requester? _selectedRequester;

    [ObservableProperty]
    private string _relatedClassesText = string.Empty;

    [ObservableProperty]
    private string _originalPaper = "auto";

    [ObservableProperty]
    private string _detectedPaperLabel = "(Gốc: A4)";

    [ObservableProperty]
    private bool _fitToPaper = true;

    [ObservableProperty]
    private string _scaleMode = "fit";

    [ObservableProperty]
    private int _scalePercent = 100;

    [ObservableProperty]
    private int _selectedDuplex = 1;

    [ObservableProperty]
    private string _selectedLayoutMode = "standard";

    [ObservableProperty]
    private int _selectedColor;

    [ObservableProperty]
    private int _staple;

    [ObservableProperty]
    private int _coverMode;

    [ObservableProperty]
    private bool _isCoverEnabled;

    [ObservableProperty]
    private int _coverPosition = 1;

    [ObservableProperty]
    private int _coverTrayCode;

    [ObservableProperty]
    private int _coverDuplex;

    [ObservableProperty]
    private string _coverStatusSummary = "Không in bìa riêng";

    [ObservableProperty]
    private string _orientation = "auto";

    [ObservableProperty]
    private bool _collate = true;

    [ObservableProperty]
    private int _copies = 1;

    [ObservableProperty]
    private string _pageRange = string.Empty;

    [ObservableProperty]
    private string _pageRangeErrorText = string.Empty;

    [ObservableProperty]
    private bool _hasPageRangeError;

    [ObservableProperty]
    private string _noteText = string.Empty;

    [ObservableProperty]
    private string _driverStatusText = "⏳ Đang đọc thông số Driver máy in Windows...";

    [ObservableProperty]
    private bool _isCustomDriverExtra;

    [ObservableProperty]
    private string _configSummaryText = "🏷️ A4 → A4 | 2 mặt (dài) | Đen trắng | Chuẩn | Không ghim | Không bìa | GDI Driver";

    [ObservableProperty]
    private string _unitPriceText = "0 đ / tờ";

    [ObservableProperty]
    private string _sheetsCalcText = "0 tờ";

    [ObservableProperty]
    private string _calcAmountText = "0 đ";

    [ObservableProperty]
    private bool _isOverrideAmount;

    [ObservableProperty]
    private string _overrideAmountText = "0";

    [ObservableProperty]
    private bool _isFree;

    [ObservableProperty]
    private string _freeReasonText = string.Empty;

    // Preview state
    [ObservableProperty]
    private BitmapImage? _previewImage;

    [ObservableProperty]
    private int _previewPageIndex = 1;

    [ObservableProperty]
    private int _previewTotalPages;

    [ObservableProperty]
    private double _previewZoom = 1.0;

    [ObservableProperty]
    private string _previewZoomLabel = "100%";

    [ObservableProperty]
    private string _previewPageLabel = "Trang 0 / 0";

    // ==================== TAB 2: LỊCH SỬ IN ====================
    public ObservableCollection<PrintJob> HistoryJobs { get; } = [];

    [ObservableProperty]
    private string _historySearchText = string.Empty;

    [ObservableProperty]
    private string _historyTimeFilter = "all";

    [ObservableProperty]
    private PrintJob? _selectedHistoryJob;

    // ==================== TAB 3: BÁO CÁO & THU TIỀN ====================
    public ObservableCollection<RequesterReportRow> ReportRows { get; } = [];

    [ObservableProperty]
    private string _historySummaryText = "📊 Tổng hợp theo bộ lọc (0 lượt hợp lệ): Tổng 0 tờ  |  📄 A3: 0 tờ  |  📃 A4 thường: 0 tờ  |  🎨 A4 bìa: 0 tờ  |  💰 0 đ";

    [ObservableProperty]
    private string _reportSummaryText = "📊 Tổng hợp kỳ báo cáo (0 lượt): Tổng 0 tờ  |  📄 A3: 0 tờ  |  📃 A4 thường: 0 tờ  |  🎨 A4 bìa: 0 tờ  |  💰 0 đ";

    [ObservableProperty]
    private string _dashboardTodayText = "Hôm nay: 0 lượt | 0 tờ (A3: 0 • A4 thường: 0 • A4 bìa: 0) | 0 đ";

    [ObservableProperty]
    private string _dashboardDebtText = "Tổng nợ chưa thu: 0 đ (0 lượt chưa thu)";

    [ObservableProperty]
    private string _reportTimeRange = "month";

    [ObservableProperty]
    private RequesterReportRow? _selectedReportRow;

    // ==================== TAB 4: BẢNG GIÁ ====================
    public ObservableCollection<PriceRule> PriceRules { get; } = [];

    [ObservableProperty]
    private PriceRule? _selectedPriceRule;

    [ObservableProperty]
    private string _pricingUnit = "sheet";

    [ObservableProperty]
    private int _editPriceValue = 350;

    [ObservableProperty]
    private string _newPricePaper = "A4";

    [ObservableProperty]
    private int _newPriceColor;

    [ObservableProperty]
    private int _newPriceDuplex = 1;

    [ObservableProperty]
    private int _newPriceVal = 350;

    // ==================== TAB 5: ĐỒNG BỘ 2 MÁY ====================
    public ObservableCollection<string> SyncLogs { get; } = [];

    [ObservableProperty]
    private string _cloudSyncFolder = string.Empty;

    [ObservableProperty]
    private bool _cloudAutoSync = true;

    [ObservableProperty]
    private int _appliedSyncEventCount;

    // ==================== TAB 6: CÀI ĐẶT & DANH MỤC ====================
    public ObservableCollection<Requester> ClassList { get; } = [];
    public ObservableCollection<Requester> TeacherList { get; } = [];

    [ObservableProperty]
    private Requester? _selectedClassRow;

    [ObservableProperty]
    private int _editClassStudentCount = 45;

    [ObservableProperty]
    private Requester? _selectedTeacherRow;

    [ObservableProperty]
    private string _newTeacherName = string.Empty;

    [ObservableProperty]
    private string _newTeacherDept = string.Empty;

    [ObservableProperty]
    private string _schoolNameSetting = "TRƯỜNG THPT BẮC ĐÔNG QUAN";

    [ObservableProperty]
    private string _storageDirSetting = @"D:\DeDaIn";

    [ObservableProperty]
    private string _excelPathSetting = @"D:\DeDaIn\TongHopInAn.xlsx";

    [ObservableProperty]
    private string _printEngineSetting = "gdi";

    [ObservableProperty]
    private int _gdiRenderDpiSetting = 300;

    // ==================== INITIALIZATION ====================

    private void LoadInitialData()
    {
        LoadSettingsAndSync();
        RefreshPrinters();
        LoadPresets();
        RefreshRequesters();
        RefreshHistory();
        RefreshReports();
        LoadPriceRules();
        RecalculateCost();
    }

    private void RefreshAllDataAfterSync()
    {
        RefreshRequesters();
        RefreshHistory();
        RefreshReports();
        LoadPriceRules();
        AppliedSyncEventCount = _deltaSync.GetAppliedEventCount();
    }

    partial void OnRequesterSearchTextChanged(string value) => FilterRequesters();

    partial void OnSelectedRequesterChanged(Requester? value)
    {
        if (value == null) return;
        if (value.Type == "class")
        {
            if (string.IsNullOrWhiteSpace(RelatedClassesText))
                RelatedClassesText = value.Name;
            if (value.StudentCount > 0)
            {
                Copies = value.StudentCount;
                StatusMessage = $"💡 Đã tự động đặt số bản in = {value.StudentCount} (theo sĩ số lớp {value.Name})";
            }
        }
        RecalculateCost();
    }

    partial void OnSelectedPrinterChanged(WindowsPrinterInfo? value)
    {
        if (_suppressUiSync) return;
        LoadPrinterDriverData(value?.WindowsName ?? string.Empty);
    }

    partial void OnSelectedDriverPaperChanged(DriverPaperInfo? value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnSelectedDriverBinChanged(DriverBinInfo? value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnSelectedCoverBinChanged(DriverBinInfo? value)
    {
        if (_suppressUiSync) return;
        CoverTrayCode = value?.Code ?? 0;
        OnConfigChanged();
    }
    partial void OnSelectedMediaTypeChanged(DriverMediaTypeInfo? value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnSelectedResolutionChanged(DriverResolutionInfo? value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnSelectedColorChanged(int value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnSelectedDuplexChanged(int value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnStapleChanged(int value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnCoverDuplexChanged(int value) { if (!_suppressUiSync) OnConfigChanged(); }

    partial void OnIsCoverEnabledChanged(bool value)
    {
        if (_suppressUiSync) return;
        _suppressUiSync = true;
        CoverMode = value ? (CoverPosition is 1 or 2 or 3 or 4 ? CoverPosition : 1) : 0;
        _suppressUiSync = false;
        OnConfigChanged();
    }

    partial void OnCoverPositionChanged(int value)
    {
        if (_suppressUiSync) return;
        if (IsCoverEnabled)
        {
            _suppressUiSync = true;
            CoverMode = value;
            _suppressUiSync = false;
            OnConfigChanged();
        }
    }

    partial void OnCoverModeChanged(int value)
    {
        if (_suppressUiSync) return;
        _suppressUiSync = true;
        IsCoverEnabled = value != 0;
        if (value != 0) CoverPosition = value;
        _suppressUiSync = false;
        OnConfigChanged();
    }
    partial void OnOrientationChanged(string value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnCollateChanged(bool value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnOriginalPaperChanged(string value) { if (!_suppressUiSync) OnConfigChanged(); }
    partial void OnCopiesChanged(int value)
    {
        if (_suppressUiSync) return;
        RecalculateCost();
        if (SelectedQueueItem != null)
            SelectedQueueItem.SavedConfig = BuildCurrentFullConfig();
    }
    partial void OnPageRangeChanged(string value)
    {
        if (_suppressUiSync) return;
        RecalculateCost();
        if (SelectedQueueItem != null)
            SelectedQueueItem.SavedConfig = BuildCurrentFullConfig();
    }
    partial void OnScalePercentChanged(int value)
    {
        if (_suppressUiSync) return;
        OnConfigChanged();
    }
    partial void OnIsFreeChanged(bool value) { if (!_suppressUiSync) RecalculateCost(); }
    partial void OnIsOverrideAmountChanged(bool value) { if (!_suppressUiSync) RecalculateCost(); }
    partial void OnOverrideAmountTextChanged(string value) { if (!_suppressUiSync) RecalculateCost(); }

    partial void OnFitToPaperChanged(bool value)
    {
        if (_suppressUiSync) return;
        _suppressUiSync = true;
        ScaleMode = value ? "fit" : "actual";
        _suppressUiSync = false;
        OnConfigChanged();
    }

    partial void OnScaleModeChanged(string value)
    {
        if (_suppressUiSync) return;
        _suppressUiSync = true;
        FitToPaper = value is "fit" or "shrink";
        _suppressUiSync = false;
        OnConfigChanged();
    }

    partial void OnSelectedLayoutModeChanged(string value)
    {
        if (_suppressUiSync) return;
        if (value == "booklet")
        {
            _suppressUiSync = true;
            SelectedDuplex = 2; // Booklet can 2 mat lat canh ngan
            _suppressUiSync = false;
        }
        OnConfigChanged();
    }

    partial void OnSelectedPresetChanged(Preset? value)
    {
        if (_suppressUiSync || value == null) return;
        ApplyPresetData(value);
    }

    partial void OnSelectedQueueItemChanged(PrintQueueItem? value)
    {
        if (value == null)
        {
            PreviewImage = null;
            PreviewTotalPages = 0;
            PreviewPageIndex = 0;
            PreviewPageLabel = "Trang 0 / 0";
            DetectedPaperLabel = "(Gốc: -)";
            RecalculateCost();
            return;
        }

        DetectedPaperLabel = $"(Gốc: {value.DetectedPaper})";
        if (value.SavedConfig != null)
            ApplyConfigModelToMainUi(value.SavedConfig);

        PreviewPageIndex = 1;
        PreviewTotalPages = Math.Max(1, value.PageCount);
        _ = LoadPreviewPageAsync();
        RecalculateCost();
    }

    partial void OnHistorySearchTextChanged(string value) => RefreshHistory();
    partial void OnHistoryTimeFilterChanged(string value) => RefreshHistory();
    partial void OnReportTimeRangeChanged(string value) => RefreshReports();

    partial void OnSelectedPriceRuleChanged(PriceRule? value)
    {
        if (value != null)
            EditPriceValue = (int)Math.Round(value.PricePerUnit);
    }

    partial void OnSelectedClassRowChanged(Requester? value)
    {
        if (value != null)
            EditClassStudentCount = value.StudentCount > 0 ? value.StudentCount : 45;
    }

    partial void OnCloudAutoSyncChanged(bool value)
    {
        _deltaSync.SetAutoSyncEnabled(value);
        UpdateSyncBadge();
    }

    private void OnConfigChanged()
    {
        UpdateConfigSummary();
        RecalculateCost();
        if (SelectedQueueItem != null)
            SelectedQueueItem.SavedConfig = BuildCurrentFullConfig();
    }

    // ==================== PRINTER & DRIVER LOGIC (v2.0.0) ====================

    [RelayCommand]
    private void RefreshPrinters()
    {
        var printers = _printer.ListWindowsPrinters(forceRefresh: true);
        _suppressUiSync = true;
        Printers.Clear();
        foreach (var p in printers)
            Printers.Add(p);
        SelectedPrinter = Printers.FirstOrDefault();
        _suppressUiSync = false;

        LoadPrinterDriverData(SelectedPrinter?.WindowsName ?? string.Empty, syncUiFromDriver: true);
        StatusMessage = $"Đã làm mới danh sách máy in: tìm thấy {Printers.Count} máy in.";
    }

    private void LoadPrinterDriverData(string printerName, bool syncUiFromDriver = true)
    {
        if (string.IsNullOrWhiteSpace(printerName))
        {
            _currentDriverCaps = new PrinterCapabilities();
            _currentDevModeBytes = null;
            DriverStatusText = "Chưa có máy in nào được chọn.";
            IsCustomDriverExtra = false;
            return;
        }

        _currentDriverCaps = _winDriver.GetPrinterCapabilities(printerName);
        if (_currentPrinterForDevMode != printerName || _currentDevModeBytes == null)
        {
            _currentDevModeBytes = _currentDriverCaps.DefaultDevModeBytes ?? _winDriver.GetDefaultDevModeBytes(printerName);
            _currentPrinterForDevMode = printerName;
        }

        var defParsed = _currentDriverCaps.DefaultParsed;
        string prevPaper = (syncUiFromDriver && defParsed != null && !string.IsNullOrWhiteSpace(defParsed.CanonicalPaper))
            ? defParsed.CanonicalPaper
            : (SelectedDriverPaper?.Canonical ?? "A4");
        int prevPaperCode = syncUiFromDriver && defParsed != null ? defParsed.PaperCode : 0;

        _suppressUiSync = true;
        DriverPapers.Clear();
        if (_currentDriverCaps.Papers.Count > 0)
        {
            foreach (var p in _currentDriverCaps.Papers)
                DriverPapers.Add(p);
        }
        else
        {
            DriverPapers.Add(new DriverPaperInfo { Code = 9, Name = "A4", Canonical = "A4" });
            DriverPapers.Add(new DriverPaperInfo { Code = 8, Name = "A3", Canonical = "A3" });
            DriverPapers.Add(new DriverPaperInfo { Code = 11, Name = "A5", Canonical = "A5" });
            DriverPapers.Add(new DriverPaperInfo { Code = 1, Name = "Letter", Canonical = "Letter" });
        }
        SelectMainPaper(prevPaperCode, prevPaper);

        DriverBins.Clear();
        CoverBins.Clear();
        DriverBins.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động (Auto Tray)" });
        CoverBins.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động / Khay 2 mặc định" });
        if (_currentDriverCaps.Bins.Count > 0)
        {
            foreach (var b in _currentDriverCaps.Bins)
            {
                DriverBins.Add(b);
                CoverBins.Add(b);
            }
        }
        else
        {
            DriverBins.Add(new DriverBinInfo { Code = 1, Name = "Khay 1 (Tray 1)" });
            DriverBins.Add(new DriverBinInfo { Code = 2, Name = "Khay 2 (Tray 2)" });
            DriverBins.Add(new DriverBinInfo { Code = 4, Name = "Khay tay (Bypass)" });
            CoverBins.Add(new DriverBinInfo { Code = 1, Name = "Khay 1 (Tray 1)" });
            CoverBins.Add(new DriverBinInfo { Code = 2, Name = "Khay 2 (Tray 2)" });
            CoverBins.Add(new DriverBinInfo { Code = 4, Name = "Khay tay (Bypass)" });
        }
        if (syncUiFromDriver && defParsed != null && defParsed.TrayCode > 0)
            SelectMainTray(defParsed.TrayCode, defParsed.BinName);
        else
            SelectedDriverBin = DriverBins.FirstOrDefault();
        SelectCoverTray(CoverTrayCode);

        DriverMediaTypes.Clear();
        DriverMediaTypes.Add(new DriverMediaTypeInfo { Code = 0, Name = "📄 Chất liệu: Mặc định Driver" });
        foreach (var m in _currentDriverCaps.MediaTypes)
            DriverMediaTypes.Add(m);
        if (syncUiFromDriver && defParsed != null && defParsed.MediaType > 0)
            SelectedMediaType = DriverMediaTypes.FirstOrDefault(m => m.Code == defParsed.MediaType) ?? DriverMediaTypes.FirstOrDefault();
        else
            SelectedMediaType = DriverMediaTypes.FirstOrDefault();

        DriverResolutions.Clear();
        DriverResolutions.Add(new DriverResolutionInfo { XDpi = 0, YDpi = 0, Label = "⚙️ DPI: Mặc định Driver" });
        foreach (var r in _currentDriverCaps.Resolutions)
            DriverResolutions.Add(r);
        if (syncUiFromDriver && defParsed != null && defParsed.ResolutionDpi > 0)
            SelectedResolution = DriverResolutions.FirstOrDefault(r => r.XDpi == defParsed.ResolutionDpi) ?? DriverResolutions.FirstOrDefault();
        else
            SelectedResolution = DriverResolutions.FirstOrDefault();

        if (syncUiFromDriver && defParsed != null)
        {
            SelectedColor = defParsed.Color;
            SelectedDuplex = defParsed.Duplex;
            Collate = defParsed.Collate;
            Staple = defParsed.Staple;
        }
        _suppressUiSync = false;

        UpdateDriverStatusStrip();
        UpdateConfigSummary();
        RecalculateCost();
    }

    private void UpdateDriverStatusStrip()
    {
        string printerName = SelectedPrinter?.WindowsName ?? string.Empty;
        if (string.IsNullOrWhiteSpace(printerName))
        {
            DriverStatusText = "Chưa chọn máy in.";
            IsCustomDriverExtra = false;
            return;
        }

        string status = _currentDriverCaps.StatusText;
        string drv = string.IsNullOrWhiteSpace(_currentDriverCaps.DriverName) ? "Windows Driver" : _currentDriverCaps.DriverName;
        string dup = _currentDriverCaps.DuplexSupported ? "2 mặt ✓" : "1 mặt";
        string col = _currentDriverCaps.ColorSupported ? "Màu ✓" : "Đen trắng";
        string stp = _currentDriverCaps.StapleSupported ? "Ghim ✓" : "Không báo ghim";
        int bins = _currentDriverCaps.Bins.Count;

        IsCustomDriverExtra = _winDriver.HasCustomDriverExtra(printerName, _currentDevModeBytes);
        DriverStatusText = IsCustomDriverExtra
            ? $"🟢 {status} | {drv} | {dup} | {col} | {stp} | {bins} khay | ✨ Đã tùy chỉnh sâu trong Driver (Finisher/Ghim/Khay)"
            : $"🟢 {status} | {drv} | {dup} | {col} | {stp} | {bins} khay | DEVMODE: Mặc định";
    }

    private void UpdateConfigSummary()
    {
        string origTxt = OriginalPaper == "auto" ? "Auto" : OriginalPaper;
        string targetTxt = SelectedDriverPaper?.Canonical ?? "A4";
        string colorTxt = SelectedColor == 1 ? "Màu" : "Đen trắng";
        string duplexTxt = SelectedDuplex == 1 ? "2 mặt (dài)" : (SelectedDuplex == 2 ? "2 mặt (ngắn)" : "1 mặt");
        string layoutTxt = SelectedLayoutMode == "2up" ? "2-Up" : (SelectedLayoutMode == "booklet" ? "Booklet" : "Chuẩn");
        string stapleTxt = Staple switch { 1 => "1 ghim góc", 2 => "2 ghim gáy", 3 => "Ghim giữa", _ => "Không ghim" };
        string covTrayTxt = SelectedCoverBin != null && SelectedCoverBin.Code > 0 ? SelectedCoverBin.Name : "Khay 2/Tự động";
        string covDupTxt = CoverDuplex == 0 ? "1 mặt" : (CoverDuplex == 2 ? "2 mặt ngắn" : "2 mặt dài");
        string coverTxt = CoverMode switch
        {
            1 => $"Bìa trước ({covTrayTxt}, {covDupTxt})",
            4 => $"Bìa sau ({covTrayTxt}, {covDupTxt})",
            2 => $"Bìa trước & sau ({covTrayTxt}, {covDupTxt})",
            3 => $"Toàn bộ từ {covTrayTxt} ({covDupTxt})",
            _ => "Không bìa"
        };
        CoverStatusSummary = CoverMode == 0 ? "Không in bìa riêng" : coverTxt;
        string engTxt = PrintEngineSetting == "gdi" ? "GDI Driver" : "Sumatra";
        ConfigSummaryText = $"🏷️ {origTxt} → {targetTxt} | {duplexTxt} | {colorTxt} | {layoutTxt} | {stapleTxt} | {coverTxt} | {engTxt}";
    }

    private PrintConfigModel BuildCurrentFullConfig()
    {
        string printerName = SelectedPrinter?.WindowsName ?? string.Empty;
        return new PrintConfigModel
        {
            PrinterName = printerName,
            OriginalPaper = OriginalPaper,
            Paper = SelectedDriverPaper?.Canonical ?? "A4",
            PaperCode = SelectedDriverPaper?.Code ?? 9,
            FitToPaper = FitToPaper,
            ScaleMode = ScaleMode,
            ScalePercent = ScalePercent,
            Color = SelectedColor,
            Duplex = SelectedDuplex,
            Copies = Math.Max(1, Copies),
            Collate = Collate,
            LayoutMode = SelectedLayoutMode,
            Staple = Staple,
            CoverMode = CoverMode,
            Tray = SelectedDriverBin != null && SelectedDriverBin.Code > 0 ? SelectedDriverBin.Name : "auto",
            TrayCode = SelectedDriverBin?.Code ?? 0,
            CoverTrayCode = CoverTrayCode,
            CoverDuplex = CoverDuplex,
            MediaType = SelectedMediaType?.Code ?? 0,
            ResolutionDpi = SelectedResolution?.XDpi ?? 0,
            Orientation = Orientation,
            PageRange = PageRange,
            PrintEngine = PrintEngineSetting,
            DevModeBytes = _currentDevModeBytes,
            DevModeB64 = WinDriverService.SerializeDevMode(_currentDevModeBytes),
            DriverSummary = !string.IsNullOrWhiteSpace(printerName)
                ? _winDriver.FormatDriverSummary(printerName, _currentDevModeBytes, _currentDriverCaps)
                : ""
        };
    }

    private void ApplyConfigModelToMainUi(PrintConfigModel cfg)
    {
        if (!string.IsNullOrWhiteSpace(cfg.PrinterName) && SelectedPrinter?.WindowsName != cfg.PrinterName)
        {
            var match = Printers.FirstOrDefault(p => p.WindowsName.Equals(cfg.PrinterName, StringComparison.OrdinalIgnoreCase));
            if (match != null)
            {
                _suppressUiSync = true;
                SelectedPrinter = match;
                _suppressUiSync = false;
                LoadPrinterDriverData(match.WindowsName, syncUiFromDriver: false);
            }
        }

        if (cfg.DevModeBytes != null)
        {
            _currentDevModeBytes = cfg.DevModeBytes;
            _currentPrinterForDevMode = SelectedPrinter?.WindowsName ?? string.Empty;
        }
        else if (!string.IsNullOrEmpty(cfg.DevModeB64))
        {
            var dm = WinDriverService.DeserializeDevMode(cfg.DevModeB64);
            if (dm != null)
            {
                _currentDevModeBytes = dm;
                _currentPrinterForDevMode = SelectedPrinter?.WindowsName ?? string.Empty;
            }
        }
        else
        {
            // Reset back to printer default DEVMODE so custom finisher/staple from a previous preset never leaks!
            string pName = SelectedPrinter?.WindowsName ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(pName))
            {
                _currentDevModeBytes = _currentDriverCaps.DefaultDevModeBytes ?? _winDriver.GetDefaultDevModeBytes(pName);
                _currentPrinterForDevMode = pName;
            }
        }

        _suppressUiSync = true;
        OriginalPaper = cfg.OriginalPaper;
        SelectMainPaper(cfg.PaperCode, cfg.Paper);
        SelectMainTray(cfg.TrayCode, cfg.Tray);
        SelectedMediaType = DriverMediaTypes.FirstOrDefault(m => m.Code == cfg.MediaType) ?? DriverMediaTypes.FirstOrDefault();
        SelectedResolution = DriverResolutions.FirstOrDefault(r => r.XDpi == cfg.ResolutionDpi) ?? DriverResolutions.FirstOrDefault();
        ScaleMode = cfg.ScaleMode;
        FitToPaper = cfg.ScaleMode is "fit" or "shrink";
        ScalePercent = cfg.ScalePercent;
        SelectedColor = cfg.Color;
        SelectedDuplex = cfg.Duplex;
        SelectedLayoutMode = cfg.LayoutMode;
        Staple = cfg.Staple;
        CoverMode = cfg.CoverMode;
        IsCoverEnabled = cfg.CoverMode != 0;
        if (cfg.CoverMode != 0) CoverPosition = cfg.CoverMode;
        CoverTrayCode = cfg.CoverTrayCode;
        SelectCoverTray(cfg.CoverTrayCode);
        CoverDuplex = cfg.CoverDuplex;
        Orientation = cfg.Orientation;
        PageRange = cfg.PageRange;
        Collate = cfg.Collate;
        if (cfg.Copies > 0) Copies = cfg.Copies;
        PrintEngineSetting = cfg.PrintEngine;
        _suppressUiSync = false;

        UpdateDriverStatusStrip();
        UpdateConfigSummary();
        RecalculateCost();
    }

    private void SelectMainPaper(int paperCode, string paperName)
    {
        if (paperCode > 0)
        {
            var byCode = DriverPapers.FirstOrDefault(p => p.Code == paperCode);
            if (byCode != null) { SelectedDriverPaper = byCode; return; }
        }
        string norm = TextHelper.NormalizePaperName(paperName);
        var byNorm = DriverPapers.FirstOrDefault(p => p.Canonical.Equals(norm, StringComparison.OrdinalIgnoreCase));
        SelectedDriverPaper = byNorm ?? DriverPapers.FirstOrDefault();
    }

    private void SelectMainTray(int trayCode, string trayKey)
    {
        if (trayCode > 0)
        {
            var byCode = DriverBins.FirstOrDefault(b => b.Code == trayCode);
            if (byCode != null) { SelectedDriverBin = byCode; return; }
        }
        if (!string.IsNullOrWhiteSpace(trayKey) && trayKey != "auto")
        {
            string clean = trayKey.Replace(" ", "").Replace("_", "").ToLowerInvariant();
            var byName = DriverBins.FirstOrDefault(b =>
            {
                string bc = b.Name.Replace(" ", "").Replace("_", "").ToLowerInvariant();
                return bc == clean || bc.Contains(clean);
            });
            if (byName != null) { SelectedDriverBin = byName; return; }
        }
        SelectedDriverBin = DriverBins.FirstOrDefault();
    }

    private void SelectCoverTray(int trayCode)
    {
        if (trayCode > 0)
        {
            var byCode = CoverBins.FirstOrDefault(b => b.Code == trayCode);
            if (byCode != null) { SelectedCoverBin = byCode; return; }
        }
        SelectedCoverBin = CoverBins.FirstOrDefault();
    }

    public void OpenNativeDriverPreferences(nint parentHwnd)
    {
        string printerName = SelectedPrinter?.WindowsName ?? string.Empty;
        if (string.IsNullOrWhiteSpace(printerName))
        {
            MessageBox.Show("Vui lòng chọn máy in trước.", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var cfg = BuildCurrentFullConfig();
        byte[]? prepared = _winDriver.UpdateDevModeBytes(printerName, _currentDevModeBytes, new DevModeOverrides
        {
            PaperCode = cfg.PaperCode > 0 ? cfg.PaperCode : null,
            TrayCode = cfg.TrayCode > 0 ? cfg.TrayCode : null,
            MediaType = cfg.MediaType > 0 ? cfg.MediaType : null,
            ResolutionDpi = cfg.ResolutionDpi > 0 ? cfg.ResolutionDpi : null,
            Color = cfg.Color,
            Duplex = cfg.Duplex,
            Copies = cfg.Copies,
            Collate = cfg.Collate,
            Staple = cfg.Staple,
            Orientation = cfg.Orientation is "portrait" or "landscape" ? cfg.Orientation : null
        });

        var res = _winDriver.OpenDriverPreferencesModal(printerName, parentHwnd, prepared);
        if (res == null) return;

        _currentDevModeBytes = res.DevModeBytes;
        _currentPrinterForDevMode = printerName;

        _suppressUiSync = true;
        SelectMainPaper(res.Parsed.PaperCode, res.Parsed.CanonicalPaper);
        SelectMainTray(res.Parsed.TrayCode, res.Parsed.BinName);
        SelectedMediaType = DriverMediaTypes.FirstOrDefault(m => m.Code == res.Parsed.MediaType) ?? DriverMediaTypes.FirstOrDefault();
        SelectedResolution = DriverResolutions.FirstOrDefault(r => r.XDpi == res.Parsed.ResolutionDpi) ?? DriverResolutions.FirstOrDefault();
        SelectedColor = res.Parsed.Color;
        SelectedDuplex = res.Parsed.Duplex;
        Staple = res.Parsed.Staple;
        if (res.Parsed.Orientation is "portrait" or "landscape")
            Orientation = res.Parsed.Orientation;
        if (res.Parsed.Copies > 0) Copies = res.Parsed.Copies;
        Collate = res.Parsed.Collate;
        _suppressUiSync = false;

        UpdateDriverStatusStrip();
        UpdateConfigSummary();
        RecalculateCost();
        if (SelectedQueueItem != null)
            SelectedQueueItem.SavedConfig = BuildCurrentFullConfig();
        StatusMessage = $"✅ Đã cập nhật Driver Preferences: {res.Summary}";
    }

    [RelayCommand]
    private void OpenPrinterQueue()
    {
        string pname = SelectedPrinter?.WindowsName ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(pname))
            WinDriverService.OpenPrinterQueue(pname);
    }

    public void OpenPrintConfigDialog(Window owner)
    {
        var dlg = new PrintConfigWindow(_repo, _winDriver, BuildCurrentFullConfig()) { Owner = owner };
        dlg.PresetsChanged += () => LoadPresets();
        bool? result = dlg.ShowDialog();
        LoadPresets();
        if (result == true)
        {
            ApplyConfigModelToMainUi(dlg.ResultConfig);
            if (SelectedQueueItem != null)
                SelectedQueueItem.SavedConfig = dlg.ResultConfig.Clone();
            StatusMessage = "✅ Đã áp dụng cấu hình in chi tiết.";
        }
    }

    public void SaveCurrentAsPreset(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return;
        var cfg = BuildCurrentFullConfig();
        if (!string.IsNullOrWhiteSpace(cfg.PrinterName))
        {
            byte[]? syncedDm = _winDriver.UpdateDevModeBytes(cfg.PrinterName, cfg.DevModeBytes, new DevModeOverrides
            {
                PaperCode = cfg.PaperCode > 0 ? cfg.PaperCode : null,
                TrayCode = cfg.TrayCode > 0 ? cfg.TrayCode : null,
                MediaType = cfg.MediaType > 0 ? cfg.MediaType : null,
                ResolutionDpi = cfg.ResolutionDpi > 0 ? cfg.ResolutionDpi : null,
                Color = cfg.Color,
                Duplex = cfg.Duplex,
                Copies = cfg.Copies,
                Collate = cfg.Collate,
                Staple = cfg.Staple,
                Orientation = cfg.Orientation is "portrait" or "landscape" ? cfg.Orientation : null
            });
            if (syncedDm != null)
            {
                cfg.DevModeBytes = syncedDm;
                cfg.DevModeB64 = WinDriverService.SerializeDevMode(syncedDm);
                cfg.DriverSummary = _winDriver.FormatDriverSummary(cfg.PrinterName, syncedDm, _currentDriverCaps);
            }
        }
        long newId = _repo.CreatePreset(new Preset
        {
            Name = name.Trim(),
            PrinterName = cfg.PrinterName,
            OriginalPaper = cfg.OriginalPaper,
            Paper = cfg.Paper,
            PaperCode = cfg.PaperCode,
            FitToPaper = cfg.FitToPaper ? 1 : 0,
            Duplex = cfg.Duplex,
            Color = cfg.Color,
            LayoutMode = cfg.LayoutMode,
            Staple = cfg.Staple,
            CoverMode = cfg.CoverMode,
            CoverTrayCode = cfg.CoverTrayCode,
            CoverDuplex = cfg.CoverDuplex,
            Tray = cfg.Tray,
            TrayCode = cfg.TrayCode,
            MediaType = cfg.MediaType,
            ResolutionDpi = cfg.ResolutionDpi,
            CollateCopies = cfg.Collate ? 1 : 0,
            ScaleMode = cfg.ScaleMode,
            ScalePercent = cfg.ScalePercent,
            Copies = cfg.Copies,
            Orientation = cfg.Orientation,
            DevmodeB64 = cfg.DevModeB64,
            DriverSummary = cfg.DriverSummary
        });
        LoadPresets(newId);
        StatusMessage = $"✅ Đã lưu mẫu cấu hình: '{name.Trim()}'";
    }

    [RelayCommand]
    private void ApplyQuickPreset(Preset? preset)
    {
        if (preset == null) return;
        var fresh = _repo.GetPresetById(preset.Id) ?? preset;
        _suppressUiSync = true;
        SelectedPreset = Presets.FirstOrDefault(p => p.Id == fresh.Id) ?? fresh;
        _suppressUiSync = false;
        ApplyPresetData(fresh);
        StatusMessage = $"✅ Đã áp dụng mẫu cấu hình: '{fresh.Name}'";
    }

    [RelayCommand]
    private void DeleteSelectedPreset()
    {
        if (SelectedPreset == null || SelectedPreset.Id <= 0)
        {
            MessageBox.Show("Vui lòng chọn mẫu cấu hình cần xóa!", "Chưa chọn mẫu", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        DeletePreset(SelectedPreset);
    }

    [RelayCommand]
    private void DeletePreset(Preset? preset)
    {
        if (preset == null || preset.Id <= 0) return;
        if (MessageBox.Show(
                $"Bạn có chắc chắn muốn xóa mẫu cấu hình '{preset.Name}' không?",
                "Xác nhận xóa mẫu",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question) == MessageBoxResult.Yes)
        {
            _repo.DeletePreset(preset.Id);
            if (SelectedPreset?.Id == preset.Id)
            {
                _suppressUiSync = true;
                SelectedPreset = null;
                _suppressUiSync = false;
            }
            LoadPresets();
            StatusMessage = $"🗑️ Đã xóa mẫu cấu hình: '{preset.Name}'";
        }
    }

    private void ApplyPresetData(Preset p)
    {
        ApplyConfigModelToMainUi(new PrintConfigModel
        {
            PrinterName = string.IsNullOrWhiteSpace(p.PrinterName) ? (SelectedPrinter?.WindowsName ?? "") : p.PrinterName,
            OriginalPaper = p.OriginalPaper,
            Paper = p.Paper,
            PaperCode = p.PaperCode,
            FitToPaper = p.FitToPaper == 1,
            ScaleMode = string.IsNullOrWhiteSpace(p.ScaleMode) ? (p.FitToPaper == 1 ? "fit" : "actual") : p.ScaleMode,
            ScalePercent = p.ScalePercent > 0 ? p.ScalePercent : 100,
            Color = p.Color,
            Duplex = p.Duplex,
            Copies = p.Copies > 0 ? p.Copies : 1,
            Collate = p.CollateCopies == 1,
            LayoutMode = string.IsNullOrWhiteSpace(p.LayoutMode) ? "standard" : p.LayoutMode,
            Staple = p.Staple,
            CoverMode = p.CoverMode,
            CoverTrayCode = p.CoverTrayCode,
            CoverDuplex = p.CoverDuplex,
            Tray = string.IsNullOrWhiteSpace(p.Tray) ? "auto" : p.Tray,
            TrayCode = p.TrayCode,
            MediaType = p.MediaType,
            ResolutionDpi = p.ResolutionDpi,
            Orientation = string.IsNullOrWhiteSpace(p.Orientation) ? "auto" : p.Orientation,
            PrintEngine = PrintEngineSetting,
            DevModeB64 = p.DevmodeB64 ?? string.Empty
        });

        if (SelectedQueueItem != null)
            SelectedQueueItem.SavedConfig = BuildCurrentFullConfig();
    }

    [RelayCommand]
    private void ApplyConfigToAll()
    {
        if (QueueItems.Count == 0)
        {
            MessageBox.Show("Hàng đợi đang trống!", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        var cfg = BuildCurrentFullConfig();
        foreach (var item in QueueItems)
            item.SavedConfig = cfg.Clone();
        MessageBox.Show($"Đã áp dụng cấu hình in & Driver hiện tại cho toàn bộ {QueueItems.Count} file trong hàng đợi!", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    // ==================== QUEUE, CONVERSION & PREVIEW ====================

    private void LoadPresets(long? selectPresetId = null)
    {
        long? targetId = selectPresetId ?? SelectedPreset?.Id;
        _suppressUiSync = true;
        Presets.Clear();
        foreach (var p in _repo.GetPresets())
            Presets.Add(p);
        SelectedPreset = targetId.HasValue ? Presets.FirstOrDefault(p => p.Id == targetId.Value) : null;
        _suppressUiSync = false;
    }

    public void RefreshRequesters()
    {
        FilterRequesters();
        RecentRequesters.Clear();
        foreach (var r in _repo.GetRecentRequesters(3))
            RecentRequesters.Add(r);

        ClassList.Clear();
        foreach (var c in _repo.GetCachedRequesters(activeOnly: true).Where(r => r.Type == "class").OrderBy(r => r.Grade).ThenBy(r => r.Name))
            ClassList.Add(c);

        TeacherList.Clear();
        foreach (var t in _repo.GetCachedRequesters(activeOnly: true).Where(r => r.Type == "teacher").OrderBy(r => r.Name))
            TeacherList.Add(t);
    }

    private void FilterRequesters()
    {
        var current = SelectedRequester;
        FilteredRequesters.Clear();
        foreach (var r in _repo.SearchRequesters(RequesterSearchText))
            FilteredRequesters.Add(r);
        if (current != null)
            SelectedRequester = FilteredRequesters.FirstOrDefault(r => r.Id == current.Id) ?? FilteredRequesters.FirstOrDefault();
        else if (FilteredRequesters.Count > 0)
            SelectedRequester = FilteredRequesters[0];
    }

    [RelayCommand]
    private void SelectRecentRequester(Requester? req)
    {
        if (req == null) return;
        if (!string.IsNullOrWhiteSpace(RequesterSearchText))
            RequesterSearchText = string.Empty;
        SelectedRequester = FilteredRequesters.FirstOrDefault(r => r.Id == req.Id) ?? req;
    }

    public async Task AddFilesToQueueAsync(IEnumerable<string> filePaths)
    {
        var files = filePaths.Where(File.Exists).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (files.Count == 0) return;

        var addedItems = new List<PrintQueueItem>();
        foreach (string file in files)
        {
            if (QueueItems.Any(q => string.Equals(q.FilePath, file, StringComparison.OrdinalIgnoreCase)))
                continue;

            var fastInfo = _inspector.InspectFast(file);
            var item = new PrintQueueItem
            {
                FilePath = file,
                Title = Path.GetFileNameWithoutExtension(file),
                FileType = Path.GetExtension(file).TrimStart('.').ToLowerInvariant(),
                IsOfficeFile = fastInfo.IsOfficeFile,
                PdfPath = Path.GetExtension(file).Equals(".pdf", StringComparison.OrdinalIgnoreCase) ? file : string.Empty,
                PageCount = fastInfo.PageCount,
                IsExactPageCount = fastInfo.IsExactPageCount,
                DetectedPaper = fastInfo.PaperSize,
                IsReady = !fastInfo.IsOfficeFile && !FastDocumentInspector.IsImageFile(file),
                StatusText = fastInfo.IsOfficeFile || FastDocumentInspector.IsImageFile(file) ? "Đang chuẩn bị PDF..." : "Sẵn sàng",
                SavedConfig = BuildCurrentFullConfig()
            };
            QueueItems.Add(item);
            addedItems.Add(item);
            SelectedQueueItem ??= item;
        }

        if (addedItems.Count == 0) return;

        IsConvertingQueue = true;
        QueueConvertProgress = 0;
        int done = 0;

        await Task.Run(() =>
        {
            foreach (var item in addedItems)
            {
                var (ok, pdfPath, pages, err) = _converter.ConvertToPdf(item.FilePath);
                string paper = ok ? _pdf.DetectPdfPaperSize(pdfPath) : "A4";
                done++;
                int pct = (int)(done * 100.0 / addedItems.Count);

                RunOnUi(() =>
                {
                    QueueConvertProgress = pct;
                    if (ok)
                    {
                        item.PdfPath = pdfPath;
                        item.PageCount = pages;
                        item.IsExactPageCount = true;
                        item.DetectedPaper = paper;
                        item.IsReady = true;
                        item.StatusText = "Sẵn sàng";
                    }
                    else
                    {
                        item.HasError = true;
                        item.IsReady = false;
                        item.StatusText = $"Lỗi: {err}";
                    }

                    if (SelectedQueueItem == item)
                    {
                        DetectedPaperLabel = $"(Gốc: {item.DetectedPaper})";
                        PreviewPageIndex = 1;
                        PreviewTotalPages = Math.Max(1, item.PageCount);
                        RecalculateCost();
                        if (ok) _ = LoadPreviewPageAsync();
                    }
                });
            }
        });

        IsConvertingQueue = false;
        StatusMessage = $"Đã nạp xong {addedItems.Count} file vào hàng đợi.";
    }

    [RelayCommand]
    private void RemoveSelectedQueueItem()
    {
        if (SelectedQueueItem == null) return;
        QueueItems.Remove(SelectedQueueItem);
        SelectedQueueItem = QueueItems.FirstOrDefault();
    }

    [RelayCommand]
    private void ClearQueue()
    {
        QueueItems.Clear();
        SelectedQueueItem = null;
    }

    [RelayCommand]
    private async Task PrevPreviewPageAsync()
    {
        if (PreviewPageIndex > 1)
        {
            PreviewPageIndex--;
            await LoadPreviewPageAsync();
        }
    }

    [RelayCommand]
    private async Task NextPreviewPageAsync()
    {
        if (PreviewPageIndex < PreviewTotalPages)
        {
            PreviewPageIndex++;
            await LoadPreviewPageAsync();
        }
    }

    [RelayCommand]
    private async Task ZoomInPreviewAsync()
    {
        PreviewZoom = Math.Min(3.0, PreviewZoom * 1.25);
        PreviewZoomLabel = $"{(int)(PreviewZoom * 100)}%";
        await LoadPreviewPageAsync();
    }

    [RelayCommand]
    private async Task ZoomOutPreviewAsync()
    {
        PreviewZoom = Math.Max(0.4, PreviewZoom * 0.8);
        PreviewZoomLabel = $"{(int)(PreviewZoom * 100)}%";
        await LoadPreviewPageAsync();
    }

    [RelayCommand]
    private async Task ZoomResetPreviewAsync()
    {
        PreviewZoom = 1.0;
        PreviewZoomLabel = "100%";
        await LoadPreviewPageAsync();
    }

    public void OpenFullscreenPreview(Window owner)
    {
        if (SelectedQueueItem == null || string.IsNullOrEmpty(SelectedQueueItem.PdfPath) || !File.Exists(SelectedQueueItem.PdfPath))
        {
            MessageBox.Show("Chưa có file PDF nào để xem toàn màn hình.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        var dlg = new FullscreenPreviewWindow(_pdf, SelectedQueueItem.PdfPath, PreviewPageIndex) { Owner = owner };
        dlg.ShowDialog();
    }

    private async Task LoadPreviewPageAsync()
    {
        var item = SelectedQueueItem;
        if (item == null || !item.IsReady || string.IsNullOrEmpty(item.PdfPath) || !File.Exists(item.PdfPath))
        {
            PreviewImage = null;
            PreviewPageLabel = "Trang 0 / 0";
            return;
        }

        int pageIdx = Math.Max(0, PreviewPageIndex - 1);
        int dpi = (int)Math.Clamp(95 * PreviewZoom, 72, 260);
        try
        {
            byte[] pngBytes = await Task.Run(() => _pdf.RenderPageToPngBytes(item.PdfPath, pageIdx, dpi));
            using var ms = new MemoryStream(pngBytes);
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = ms;
            bmp.EndInit();
            bmp.Freeze();
            PreviewImage = bmp;
            PreviewPageLabel = $"Trang {PreviewPageIndex} / {PreviewTotalPages}";
        }
        catch
        {
            PreviewImage = null;
        }
    }

    public void RecalculateCost()
    {
        if (SelectedQueueItem == null)
        {
            UnitPriceText = "0 đ / tờ";
            SheetsCalcText = "0 tờ";
            CalcAmountText = "0 đ";
            HasPageRangeError = false;
            return;
        }

        int totalPages = Math.Max(1, SelectedQueueItem.PageCount);
        var (selectedPages, rangeErr) = PdfProcessingService.ParsePageRangesStrict(PageRange, totalPages);
        HasPageRangeError = !string.IsNullOrEmpty(rangeErr);
        PageRangeErrorText = rangeErr ?? string.Empty;

        int actualPages = HasPageRangeError ? totalPages : selectedPages.Count;
        bool isBooklet = SelectedLayoutMode == "booklet";
        int nup = SelectedLayoutMode == "2up" ? 2 : 1;
        long? printerId = SelectedPrinter != null ? _repo.GetPrinterByWindowsName(SelectedPrinter.WindowsName)?.Id : null;

        var cost = _pricing.CalculatePrintCost(
            pagesCount: actualPages,
            copies: Math.Max(1, Copies),
            printerId: printerId,
            paper: SelectedDriverPaper?.Canonical ?? "A4",
            duplex: isBooklet ? 3 : SelectedDuplex,
            color: SelectedColor,
            isBooklet: isBooklet,
            nup: nup,
            coverMode: CoverMode,
            coverDuplex: CoverDuplex,
            mediaType: SelectedMediaType?.Name);

        string unitLbl = cost.UnitType == "page" ? "mặt" : "tờ";
        string bdText = PaperBreakdownHelper.FormatShortBreakdown(cost.SheetsA3, cost.SheetsA4Regular, cost.SheetsA4Cover, cost.TotalSheets);
        UnitPriceText = $"{cost.UnitPrice:N0} đ / {unitLbl}";
        SheetsCalcText = $"{cost.TotalSheets:N0} tờ [{bdText}] ({actualPages} trang x {Math.Max(1, Copies)} bản)";

        if (IsFree)
        {
            CalcAmountText = "0 đ (Miễn phí)";
        }
        else if (IsOverrideAmount && double.TryParse(OverrideAmountText.Replace(",", "").Replace(".", "").Trim(), out double ov))
        {
            CalcAmountText = $"{ov:N0} đ (Sửa tay)";
        }
        else
        {
            CalcAmountText = $"{cost.Amount:N0} đ";
        }
    }

    // ==================== EXECUTE PRINT & SAVE (v2.0.0) ====================

    [RelayCommand]
    private async Task ExecuteCurrentPrintAsync()
    {
        if (IsBusy) return;
        if (SelectedQueueItem == null)
        {
            MessageBox.Show("Vui lòng chọn một file trong hàng đợi trước!", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        await ProcessJobAsync(SelectedQueueItem, mode: "silent");
    }

    [RelayCommand]
    private async Task ExecuteSaveOnlyAsync()
    {
        if (IsBusy) return;
        if (SelectedQueueItem == null)
        {
            MessageBox.Show("Vui lòng chọn một file trong hàng đợi trước!", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        await ProcessJobAsync(SelectedQueueItem, mode: "save_only");
    }

    public async Task ExecuteWindowsNativePrintAsync(nint parentHwnd)
    {
        if (IsBusy) return;
        if (SelectedQueueItem == null || !SelectedQueueItem.IsReady || string.IsNullOrEmpty(SelectedQueueItem.PdfPath))
        {
            MessageBox.Show("Vui lòng chọn file đã sẵn sàng để in.", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var dlgRes = _winDriver.ShowNativeWindowsPrintDialog(
            parentHwnd: parentHwnd,
            currentPrinter: SelectedPrinter?.WindowsName,
            currentCopies: Math.Max(1, Copies),
            currentDuplex: SelectedDuplex,
            currentColor: SelectedColor,
            currentPaper: SelectedDriverPaper?.Canonical ?? "A4",
            totalPages: Math.Max(1, SelectedQueueItem.PageCount),
            currentDevModeBytes: _currentDevModeBytes);

        if (dlgRes == null) return;

        if (!string.IsNullOrWhiteSpace(dlgRes.PrinterName))
        {
            var match = Printers.FirstOrDefault(p => p.WindowsName.Equals(dlgRes.PrinterName, StringComparison.OrdinalIgnoreCase));
            if (match != null)
            {
                _suppressUiSync = true;
                SelectedPrinter = match;
                _suppressUiSync = false;
                LoadPrinterDriverData(match.WindowsName, syncUiFromDriver: false);
            }
        }

        if (dlgRes.DevModeBytes != null)
        {
            _currentDevModeBytes = dlgRes.DevModeBytes;
            _currentPrinterForDevMode = dlgRes.PrinterName;
        }

        _suppressUiSync = true;
        SelectMainPaper(dlgRes.PaperCode, dlgRes.Paper);
        SelectMainTray(dlgRes.TrayCode, dlgRes.BinName);
        SelectedMediaType = DriverMediaTypes.FirstOrDefault(m => m.Code == dlgRes.MediaType) ?? DriverMediaTypes.FirstOrDefault();
        SelectedResolution = DriverResolutions.FirstOrDefault(r => r.XDpi == dlgRes.ResolutionDpi) ?? DriverResolutions.FirstOrDefault();
        SelectedColor = dlgRes.Color;
        SelectedDuplex = dlgRes.Duplex;
        Collate = dlgRes.Collate;
        Staple = dlgRes.Staple;
        Copies = Math.Max(1, dlgRes.Copies);
        if (!string.IsNullOrWhiteSpace(dlgRes.PageRange))
            PageRange = dlgRes.PageRange;
        _suppressUiSync = false;

        UpdateDriverStatusStrip();
        UpdateConfigSummary();
        RecalculateCost();
        var activeItem = SelectedQueueItem;
        if (activeItem == null) return;
        activeItem.SavedConfig = BuildCurrentFullConfig();

        await ProcessJobAsync(activeItem, mode: "silent", forceEngine: "gdi");
    }

    [RelayCommand]
    private async Task ExecuteBatchPrintAllAsync()
    {
        if (IsBusy || IsBatchPrinting) return;
        var readyItems = QueueItems.Where(q => q.IsReady).ToList();
        if (readyItems.Count == 0)
        {
            MessageBox.Show("Chưa có file nào sẵn sàng in trong hàng đợi.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        _batchCts?.Dispose();
        _batchCts = new CancellationTokenSource();
        IsBatchPrinting = true;
        BatchProgress = 0;

        int successCount = 0;
        var failedTitles = new List<string>();
        var succeededItems = new List<PrintQueueItem>();

        try
        {
            for (int i = 0; i < readyItems.Count; i++)
            {
                if (_batchCts.Token.IsCancellationRequested) break;
                var item = readyItems[i];
                if (item.SavedConfig != null)
                    ApplyConfigModelToMainUi(item.SavedConfig);

                bool ok = await ProcessJobAsync(item, mode: "silent", removeFromQueue: false, showPopup: false, ct: _batchCts.Token);
                if (ok)
                {
                    successCount++;
                    succeededItems.Add(item);
                }
                else
                {
                    failedTitles.Add(item.Title);
                }

                BatchProgress = (int)((i + 1) * 100.0 / readyItems.Count);
            }
        }
        finally
        {
            IsBatchPrinting = false;
        }

        // Only remove items that actually succeeded (safe on cancel & duplicate titles)
        foreach (var item in succeededItems)
            QueueItems.Remove(item);
        SelectedQueueItem = QueueItems.FirstOrDefault();

        string summary = failedTitles.Count == 0
            ? $"✅ Đã in hàng loạt xong {successCount}/{readyItems.Count} tài liệu!"
            : $"Đã in {successCount}/{readyItems.Count} file. Lỗi/Chưa in: {string.Join(", ", failedTitles)}";
        StatusMessage = summary;
        MessageBox.Show(summary, "In hàng loạt", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    [RelayCommand]
    private void CancelBatchPrint() => _batchCts?.Cancel();

    private async Task<bool> ProcessJobAsync(
        PrintQueueItem item,
        string mode,
        bool removeFromQueue = true,
        bool showPopup = true,
        string? forceEngine = null,
        CancellationToken ct = default)
    {
        if (!item.IsReady || string.IsNullOrEmpty(item.PdfPath) || !File.Exists(item.PdfPath))
        {
            if (showPopup)
                MessageBox.Show("File này chưa chuyển đổi PDF xong hoặc bị lỗi.", "Lỗi", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }

        if (SelectedRequester == null)
        {
            if (showPopup)
                MessageBox.Show("Vui lòng chọn Người yêu cầu (giáo viên hoặc lớp)!", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        var (selectedPages, rangeErr) = PdfProcessingService.ParsePageRangesStrict(PageRange, item.PageCount);
        if (!string.IsNullOrEmpty(rangeErr))
        {
            if (showPopup)
                MessageBox.Show(rangeErr, "Khoảng trang không hợp lệ", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        int copies = Math.Max(1, Copies);
        int warnThreshold = int.TryParse(_repo.GetSetting("warn_high_copies_threshold", "100"), out int wt) ? wt : 100;
        if (showPopup && copies >= warnThreshold)
        {
            var confirm = MessageBox.Show(
                $"Bạn đang đặt in {copies} bản. Thao tác này sẽ in số lượng giấy rất lớn.\nBạn có chắc chắn muốn in không?",
                "Xác nhận số lượng lớn",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (confirm != MessageBoxResult.Yes) return false;
        }

        IsBusy = true;
        try
        {
            string printerName = SelectedPrinter?.WindowsName ?? string.Empty;
            long? printerId = !string.IsNullOrWhiteSpace(printerName) ? _repo.GetPrinterByWindowsName(printerName)?.Id : null;

            string paper = SelectedDriverPaper?.Canonical ?? "A4";
            int paperCode = SelectedDriverPaper?.Code ?? 9;
            string trayKey = SelectedDriverBin != null && SelectedDriverBin.Code > 0 ? SelectedDriverBin.Name : "auto";
            int trayCode = SelectedDriverBin?.Code ?? 0;
            int mediaCode = SelectedMediaType?.Code ?? 0;
            int resDpi = SelectedResolution?.XDpi ?? 0;
            string engine = forceEngine ?? PrintEngineSetting;
            int renderDpi = Math.Clamp(GdiRenderDpiSetting, 150, 600);
            bool isBooklet = SelectedLayoutMode == "booklet";
            bool is2Up = SelectedLayoutMode == "2up";

            string readyPdf = item.PdfPath;
            if (selectedPages.Count < item.PageCount)
            {
                string rangeOut = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "print_jobs", $"range_{Guid.NewGuid():N}.pdf");
                readyPdf = _pdf.ExtractPagesToNewPdf(readyPdf, rangeOut, selectedPages);
            }

            int duplexForPrinter = SelectedDuplex;
            string orientationForPrinter = Orientation;
            if (isBooklet)
            {
                string bookletOut = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "print_jobs", $"booklet_{Guid.NewGuid():N}.pdf");
                readyPdf = await Task.Run(() => _pdf.CreateBookletPdf(readyPdf, bookletOut, paper), ct);
                duplexForPrinter = 2; // 2 mat lat canh ngan tren to giay ngang (Landscape)
                orientationForPrinter = "landscape";
            }
            else if (is2Up)
            {
                string twoUpOut = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "print_jobs", $"2up_{Guid.NewGuid():N}.pdf");
                readyPdf = await Task.Run(() => _pdf.Create2UpPdf(readyPdf, twoUpOut, paper), ct);
                orientationForPrinter = "landscape";
            }
            else if (!string.Equals(engine, "gdi", StringComparison.OrdinalIgnoreCase) && ScaleMode == "fit" && mode != "save_only")
            {
                // Chi pre-scale PDF cho Sumatra; GDI da tu dong render & co gian truc tiep theo ScaleMode/ScalePercent
                string scaledOut = Path.Combine(Path.GetTempPath(), "QuanLyInAn", "print_jobs", $"scaled_{Guid.NewGuid():N}.pdf");
                try
                {
                    readyPdf = await Task.Run(() => _pdf.ScalePdfToTargetPaper(readyPdf, scaledOut, paper, Orientation), ct);
                }
                catch { }
            }

            string? lastPrintMsg = null;
            if (mode == "silent")
            {
                if (string.IsNullOrWhiteSpace(printerName))
                {
                    if (showPopup)
                        MessageBox.Show("Chưa chọn máy in Windows.", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
                    return false;
                }

                var printRes = await Task.Run(() => _printer.PrintPdfDocument(
                    printerName: printerName,
                    pdfPath: readyPdf,
                    engine: engine,
                    devModeBytes: _currentDevModeBytes,
                    paper: paper,
                    paperCode: paperCode,
                    duplex: duplexForPrinter,
                    color: SelectedColor,
                    copies: copies,
                    collate: Collate,
                    tray: trayKey,
                    trayCode: trayCode,
                    coverMode: CoverMode,
                    coverTrayCode: CoverTrayCode,
                    coverDuplex: CoverDuplex,
                    staple: Staple,
                    mediaType: mediaCode,
                    resolutionDpi: resDpi,
                    orientation: orientationForPrinter,
                    scaleMode: ScaleMode,
                    scalePercent: ScalePercent,
                    renderDpi: renderDpi,
                    docTitle: item.Title,
                    cancellationToken: ct), ct);

                if (!printRes.Success)
                {
                    StatusMessage = $"❌ {printRes.Error}";
                    if (showPopup)
                        MessageBox.Show(printRes.Error, "Lỗi in ấn", MessageBoxButton.OK, MessageBoxImage.Error);
                    return false;
                }
                lastPrintMsg = printRes.Message;
                StatusMessage = $"✅ {printRes.Message}";
            }

            var cost = _pricing.CalculatePrintCost(
                pagesCount: selectedPages.Count,
                copies: copies,
                printerId: printerId,
                paper: paper,
                duplex: isBooklet ? 3 : SelectedDuplex,
                color: SelectedColor,
                isBooklet: isBooklet,
                nup: is2Up ? 2 : 1,
                coverMode: CoverMode,
                coverDuplex: CoverDuplex,
                mediaType: SelectedMediaType?.Name);

            double? ovAmount = IsOverrideAmount && double.TryParse(OverrideAmountText.Replace(",", "").Replace(".", "").Trim(), out double ov)
                ? Math.Max(0, ov) : null;
            double finalAmount = IsFree ? 0 : (ovAmount ?? cost.Amount);

            var (savedOrig, savedPdf) = await Task.Run(() =>
                _storage.OrganizeAndSaveFiles(item.FilePath, readyPdf, SelectedRequester.Type, SelectedRequester.Name, copies, item.Title), ct);

            string drvSummary = !string.IsNullOrWhiteSpace(printerName)
                ? _winDriver.FormatDriverSummary(printerName, _currentDevModeBytes, _currentDriverCaps)
                : "";

            var job = new PrintJob
            {
                Title = item.Title,
                FileType = item.FileType,
                OriginalFilePath = item.FilePath,
                RequesterId = SelectedRequester.Id,
                RequesterName = SelectedRequester.Name,
                RequesterType = SelectedRequester.Type,
                RelatedClasses = string.IsNullOrWhiteSpace(RelatedClassesText) ? null : RelatedClassesText.Trim(),
                Pages = selectedPages.Count,
                PageRange = string.IsNullOrWhiteSpace(PageRange) ? "Toàn bộ" : PageRange.Trim(),
                Copies = copies,
                Sheets = cost.TotalSheets,
                SheetsA3 = cost.SheetsA3,
                SheetsA4Regular = cost.SheetsA4Regular,
                SheetsA4Cover = cost.SheetsA4Cover,
                PrinterId = printerId,
                PrinterName = printerName,
                OriginalPaper = OriginalPaper,
                Paper = paper,
                Duplex = isBooklet ? 3 : SelectedDuplex,
                Color = SelectedColor,
                LayoutMode = SelectedLayoutMode,
                Staple = Staple,
                CoverMode = CoverMode,
                CoverTrayCode = CoverTrayCode,
                CoverDuplex = CoverDuplex,
                Tray = trayKey,
                MediaType = SelectedMediaType?.Name ?? "",
                ResolutionDpi = resDpi,
                Orientation = Orientation,
                CollateCopies = Collate ? 1 : 0,
                ScaleMode = ScaleMode,
                PrintEngine = engine,
                DriverSummary = drvSummary,
                UnitPrice = cost.UnitPrice,
                Amount = finalAmount,
                AmountOverride = ovAmount,
                IsFree = IsFree ? 1 : 0,
                OverrideReason = FreeReasonText.Trim(),
                SavedPath = savedOrig,
                PdfPath = savedPdf,
                Status = "printed",
                PaidStatus = IsFree ? "paid" : "unpaid",
                PaidAt = IsFree ? DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") : null,
                Note = string.IsNullOrWhiteSpace(NoteText) ? null : NoteText.Trim()
            };

            _repo.InsertPrintJob(job, emitSyncEvent: true);

            if (removeFromQueue)
            {
                QueueItems.Remove(item);
                SelectedQueueItem = QueueItems.FirstOrDefault();
            }

            _ = Task.Run(() => _excel.ExportFullExcel());
            RefreshHistory();
            RefreshReports();
            RefreshRequesters();
            AppliedSyncEventCount = _deltaSync.GetAppliedEventCount();

            string savedBd = PaperBreakdownHelper.FormatShortBreakdown(job.SheetsA3, job.SheetsA4Regular, job.SheetsA4Cover, job.Sheets);
            StatusMessage = !string.IsNullOrWhiteSpace(lastPrintMsg)
                ? $"✅ {lastPrintMsg} | Đã lưu sổ ({job.Sheets:N0} tờ [{savedBd}] - {job.Amount:N0} đ)."
                : $"✅ Đã lưu sổ [{job.Title}] ({job.Sheets:N0} tờ [{savedBd}] - {job.Amount:N0} đ).";
            return true;
        }
        catch (OperationCanceledException)
        {
            StatusMessage = "Đã hủy lệnh in.";
            return false;
        }
        catch (Exception ex)
        {
            StatusMessage = $"❌ Lỗi xử lý tài liệu: {ex.Message}";
            if (showPopup)
                MessageBox.Show($"Lỗi xử lý tài liệu '{item.Title}':\n{ex.Message}", "Lỗi in ấn", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
        finally
        {
            IsBusy = false;
        }
    }

    // ==================== TAB 2: LỊCH SỬ IN ====================

    [RelayCommand]
    public void RefreshHistory()
    {
        var summary = _repo.GetPrintJobsSummary(HistorySearchText, "all", "all", HistoryTimeFilter);
        HistorySummaryText =
            $"📊 Tổng hợp theo bộ lọc ({summary.ValidJobs:N0} lượt hợp lệ): Tổng {summary.TotalSheets:N0} tờ  |  " +
            $"📄 A3: {summary.TotalSheetsA3:N0} tờ  |  📃 A4 thường: {summary.TotalSheetsA4Regular:N0} tờ  |  " +
            $"🎨 A4 bìa: {summary.TotalSheetsA4Cover:N0} tờ  |  💰 {summary.TotalAmount:N0} đ";

        HistoryJobs.Clear();
        foreach (var j in _repo.GetPrintJobs(HistorySearchText, "all", "all", 250, HistoryTimeFilter))
            HistoryJobs.Add(j);
    }

    [RelayCommand]
    private void OpenSelectedHistoryFile()
    {
        var path = SelectedHistoryJob?.SavedPath;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            path = SelectedHistoryJob?.PdfPath;

        if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        else
            MessageBox.Show($"Không tìm thấy file: {path}", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
    }

    [RelayCommand]
    private void OpenSelectedHistoryFolder()
    {
        var path = SelectedHistoryJob?.SavedPath;
        if (string.IsNullOrWhiteSpace(path)) path = SelectedHistoryJob?.PdfPath;
        if (!string.IsNullOrWhiteSpace(path))
        {
            string? folder = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(folder) && Directory.Exists(folder))
                Process.Start(new ProcessStartInfo("explorer.exe", $"\"{folder}\"") { UseShellExecute = true });
            else
                MessageBox.Show($"Thư mục không tồn tại: {folder}", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    public async Task ReprintHistoryJobAsync(Action switchToPrintTab)
    {
        if (SelectedHistoryJob == null) return;
        var job = _repo.GetPrintJobById(SelectedHistoryJob.Id);
        if (job == null) return;

        string? path = !string.IsNullOrWhiteSpace(job.SavedPath) && File.Exists(job.SavedPath) ? job.SavedPath
            : (!string.IsNullOrWhiteSpace(job.PdfPath) && File.Exists(job.PdfPath) ? job.PdfPath : job.OriginalFilePath);

        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
        {
            MessageBox.Show($"File lưu trữ của lượt in #{job.Id} không còn tồn tại trên đĩa:\n{path}", "Không tìm thấy file", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        if (MessageBox.Show($"Bạn có muốn nạp lại file '{job.Title}' (lượt #{job.Id}) cùng cấu hình cũ vào hàng đợi không?",
            "In lại", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;

        if (job.RequesterId.HasValue)
            SelectedRequester = FilteredRequesters.FirstOrDefault(r => r.Id == job.RequesterId.Value)
                ?? _repo.GetRequesterById(job.RequesterId.Value)
                ?? SelectedRequester;

        string restoredPageRange = string.IsNullOrWhiteSpace(job.PageRange) ||
            job.PageRange.Equals("Toàn bộ", StringComparison.OrdinalIgnoreCase) ||
            job.PageRange.Equals("Tất cả", StringComparison.OrdinalIgnoreCase)
            ? string.Empty
            : job.PageRange.Trim();

        ApplyConfigModelToMainUi(new PrintConfigModel
        {
            PrinterName = job.PrinterName ?? "",
            OriginalPaper = job.OriginalPaper,
            Paper = job.Paper,
            Color = job.Color,
            Duplex = job.LayoutMode == "booklet" ? 2 : job.Duplex,
            Copies = job.Copies,
            PageRange = restoredPageRange,
            Collate = job.CollateCopies == 1,
            LayoutMode = job.LayoutMode,
            Staple = job.Staple,
            CoverMode = job.CoverMode,
            CoverTrayCode = job.CoverTrayCode,
            CoverDuplex = job.CoverDuplex,
            Tray = job.Tray,
            ResolutionDpi = job.ResolutionDpi,
            Orientation = job.Orientation,
            ScaleMode = job.ScaleMode,
            PrintEngine = job.PrintEngine
        });

        if (!string.IsNullOrWhiteSpace(job.MediaType))
        {
            var matchedMedia = DriverMediaTypes.FirstOrDefault(m =>
                m.Name.Equals(job.MediaType, StringComparison.OrdinalIgnoreCase));
            if (matchedMedia != null)
            {
                _suppressUiSync = true;
                SelectedMediaType = matchedMedia;
                _suppressUiSync = false;
                UpdateConfigSummary();
            }
        }

        await AddFilesToQueueAsync([path]);
        switchToPrintTab();
    }

    [RelayCommand]
    private void MarkSelectedHistoryJobPaid()
    {
        if (SelectedHistoryJob == null) return;
        _repo.MarkJobsPaid(jobIds: [SelectedHistoryJob.Id]);
        _ = Task.Run(() => _excel.ExportFullExcel());
        RefreshHistory();
        RefreshReports();
        StatusMessage = $"✅ Đã đánh dấu đã thu tiền lượt in #{SelectedHistoryJob.Id}.";
    }

    [RelayCommand]
    private void CancelSelectedHistoryJob()
    {
        if (SelectedHistoryJob == null) return;
        if (MessageBox.Show($"Hủy lượt in #{SelectedHistoryJob.Id} (giữ lại bản ghi đối chiếu)?",
            "Hủy lượt in", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;

        _repo.UpdateJobStatus(SelectedHistoryJob.Id, "cancelled");
        _ = Task.Run(() => _excel.ExportFullExcel());
        RefreshHistory();
        RefreshReports();
        StatusMessage = $"Đã hủy lượt in #{SelectedHistoryJob.Id}.";
    }

    // ==================== TAB 3: BÁO CÁO & THU TIỀN ====================

    [RelayCommand]
    public void RefreshReports()
    {
        var s = _reports.GetDashboardSummary();
        DashboardTodayText =
            $"Hôm nay: {s.TodayJobs} lượt | {s.TodaySheets:N0} tờ " +
            $"(A3: {s.TodaySheetsA3:N0} • A4 thường: {s.TodaySheetsA4Regular:N0} • A4 bìa: {s.TodaySheetsA4Cover:N0}) | " +
            $"{s.TodayAmount:N0} đ";
        DashboardDebtText = $"Tổng nợ chưa thu: {s.UnpaidAmount:N0} đ ({s.UnpaidJobs} lượt chưa thu)";

        var rows = _reports.GetReportByRequesters(ReportTimeRange);
        ReportRows.Clear();
        int totalJobs = 0;
        int totalA3 = 0;
        int totalA4Reg = 0;
        int totalA4Cov = 0;
        int totalSheets = 0;
        double totalAmt = 0;
        foreach (var row in rows)
        {
            ReportRows.Add(row);
            totalJobs += row.JobCount;
            totalA3 += row.TotalSheetsA3;
            totalA4Reg += row.TotalSheetsA4Regular;
            totalA4Cov += row.TotalSheetsA4Cover;
            totalSheets += row.TotalSheets;
            totalAmt += row.TotalAmount;
        }

        ReportSummaryText =
            $"📊 Tổng hợp kỳ báo cáo ({totalJobs:N0} lượt): Tổng {totalSheets:N0} tờ  |  " +
            $"📄 A3: {totalA3:N0} tờ  |  📃 A4 thường: {totalA4Reg:N0} tờ  |  " +
            $"🎨 A4 bìa: {totalA4Cov:N0} tờ  |  💰 {totalAmt:N0} đ";
    }

    [RelayCommand]
    private void MarkSelectedRequesterPaid()
    {
        if (SelectedReportRow == null) return;
        if (SelectedReportRow.DebtAmount <= 0)
        {
            MessageBox.Show($"Đối tượng [{SelectedReportRow.Name}] không có công nợ chưa thu.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (MessageBox.Show(
                $"Đánh dấu ĐÃ THU toàn bộ công nợ ({SelectedReportRow.DebtAmount:N0} đ) của [{SelectedReportRow.Name}]?",
                "Xác nhận thu tiền",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;
        _repo.MarkJobsPaid(requesterId: SelectedReportRow.Id);
        _ = Task.Run(() => _excel.ExportFullExcel());
        RefreshReports();
        RefreshHistory();
        StatusMessage = $"✅ Đã thu toàn bộ công nợ của [{SelectedReportRow.Name}].";
    }

    [RelayCommand]
    private void ExportReceiptForSelected()
    {
        if (SelectedReportRow == null)
        {
            MessageBox.Show("Vui lòng chọn một giáo viên hoặc lớp trong bảng!", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var jobs = _reports.GetJobsForRequester(SelectedReportRow.Id, unpaidOnly: true);
        if (jobs.Count == 0)
            jobs = _reports.GetJobsForRequester(SelectedReportRow.Id, unpaidOnly: false);
        if (jobs.Count == 0)
        {
            MessageBox.Show("Không có lượt in nào để xuất phiếu thu.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        string dir = Path.Combine(_storage.GetStorageBaseDir(), "PhieuThu");
        Directory.CreateDirectory(dir);
        string safeName = TextHelper.SanitizeFilename(SelectedReportRow.Name, true, 40);
        string pdfPath = Path.Combine(dir, $"PhieuThu_{safeName}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf");

        _receipt.GenerateReceiptPdf(SelectedReportRow.Name, SelectedReportRow.Type, SelectedReportRow.DeptOrGrade, jobs, pdfPath, SchoolNameSetting);
        Process.Start(new ProcessStartInfo(pdfPath) { UseShellExecute = true });
        StatusMessage = $"🧾 Đã xuất Phiếu thu tại: {pdfPath}";
    }

    [RelayCommand]
    private async Task ExportExcelNowAsync()
    {
        IsBusy = true;
        var (ok, msg) = await Task.Run(() => _excel.ExportFullExcel());
        IsBusy = false;
        StatusMessage = msg;
        if (ok)
        {
            string excelPath = _excel.GetExcelFilePath();
            if (File.Exists(excelPath))
                Process.Start(new ProcessStartInfo(excelPath) { UseShellExecute = true });
        }
        else
        {
            MessageBox.Show(msg, "Cảnh báo Excel", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    // ==================== TAB 4: BẢNG GIÁ ====================

    private void LoadPriceRules()
    {
        PriceRules.Clear();
        foreach (var r in _repo.GetPriceRules())
            PriceRules.Add(r);
        PricingUnit = _repo.GetSetting("pricing_unit", "sheet");
    }

    [RelayCommand]
    private void SavePricingUnit()
    {
        _repo.SetSetting("pricing_unit", PricingUnit);
        RecalculateCost();
        MessageBox.Show($"Đã lưu cách tính tiền: {(PricingUnit == "sheet" ? "Tính theo Tờ giấy" : "Tính theo Mặt in")}",
            "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    [RelayCommand]
    private void SaveSelectedPriceAmount()
    {
        if (SelectedPriceRule == null)
        {
            MessageBox.Show("Vui lòng chọn một dòng quy tắc giá trong bảng!", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        if (EditPriceValue < 0)
        {
            MessageBox.Show("Đơn giá không được là số âm!", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        SelectedPriceRule.PricePerUnit = EditPriceValue;
        _repo.UpdatePriceRule(SelectedPriceRule, emitSyncEvent: true);
        LoadPriceRules();
        RecalculateCost();
        MessageBox.Show($"Đã cập nhật đơn giá thành {EditPriceValue:N0} đ!", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    [RelayCommand]
    private void AddNewPriceRule()
    {
        if (NewPriceVal < 0)
        {
            MessageBox.Show("Đơn giá không được là số âm!", "Cảnh báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        _repo.UpdatePriceRule(new PriceRule
        {
            SyncUuid = $"price-{NewPricePaper}-{NewPriceColor}-{NewPriceDuplex}-{PricingUnit}",
            Paper = NewPricePaper,
            Color = NewPriceColor,
            Duplex = NewPriceDuplex,
            PricePerUnit = NewPriceVal,
            UnitType = PricingUnit
        }, emitSyncEvent: true);
        LoadPriceRules();
        RecalculateCost();
        MessageBox.Show($"Đã thêm quy tắc giá mới: {NewPricePaper} | {NewPriceVal:N0} đ", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    [RelayCommand]
    private void ResetPriceRules()
    {
        if (MessageBox.Show("Khôi phục toàn bộ bảng giá về mức chuẩn ban đầu?", "Khôi phục", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;
        _repo.ResetDefaultPriceRules();
        LoadPriceRules();
        RecalculateCost();
        StatusMessage = "Đã khôi phục bảng giá chuẩn.";
    }

    // ==================== TAB 5: ĐỒNG BỘ 2 MÁY ====================

    private void LoadSettingsAndSync()
    {
        SchoolNameSetting = _repo.GetSetting("school_name", "TRƯỜNG THPT BẮC ĐÔNG QUAN");
        StorageDirSetting = _repo.GetSetting("storage_dir", @"D:\DeDaIn");
        ExcelPathSetting = _repo.GetSetting("excel_path", @"D:\DeDaIn\TongHopInAn.xlsx");
        PrintEngineSetting = _repo.GetSetting("print_engine", "gdi");
        GdiRenderDpiSetting = int.TryParse(_repo.GetSetting("gdi_render_dpi", "300"), out int dpi) ? dpi : 300;
        CloudSyncFolder = _deltaSync.GetCloudFolder();
        CloudAutoSync = _deltaSync.IsAutoSyncEnabled();
        AppliedSyncEventCount = _deltaSync.GetAppliedEventCount();
        UpdateSyncBadge();
    }

    private void UpdateSyncBadge()
    {
        if (string.IsNullOrWhiteSpace(CloudSyncFolder) || !Directory.Exists(CloudSyncFolder))
            SyncBadgeText = "☁️ Đồng bộ: Chưa cấu hình";
        else if (CloudAutoSync)
            SyncBadgeText = "☁️ Đồng bộ tự động: Bật";
        else
            SyncBadgeText = "☁️ Đồng bộ: Thủ công";
    }

    private void AddSyncLog(string text)
    {
        SyncLogs.Insert(0, $"[{DateTime.Now:HH:mm:ss}] {text}");
        while (SyncLogs.Count > 100)
            SyncLogs.RemoveAt(SyncLogs.Count - 1);
    }

    [RelayCommand]
    private void SaveCloudSyncSettings()
    {
        _deltaSync.SetCloudFolder(CloudSyncFolder);
        _deltaSync.SetAutoSyncEnabled(CloudAutoSync);
        UpdateSyncBadge();
        StatusMessage = "Đã lưu cấu hình thư mục đồng bộ đám mây.";
    }

    [RelayCommand]
    private async Task SyncNowAsync()
    {
        SaveCloudSyncSettings();
        IsBusy = true;
        var (_, _, msg) = await Task.Run(() => _deltaSync.SyncNow());
        IsBusy = false;
        RefreshAllDataAfterSync();
        AddSyncLog(msg);
        StatusMessage = msg;
    }

    [RelayCommand]
    private async Task ExportAllForNewMachineAsync()
    {
        SaveCloudSyncSettings();
        IsBusy = true;
        var (_, _, msg) = await Task.Run(() => _deltaSync.ExportAllLocalDataToCloud());
        IsBusy = false;
        AppliedSyncEventCount = _deltaSync.GetAppliedEventCount();
        StatusMessage = msg;
    }

    // ==================== TAB 6: CÀI ĐẶT & DANH MỤC ====================

    [RelayCommand]
    private void SaveGeneralSettings()
    {
        _repo.SetSetting("school_name", SchoolNameSetting.Trim());
        _repo.SetSetting("storage_dir", StorageDirSetting.Trim());
        _repo.SetSetting("excel_path", ExcelPathSetting.Trim());
        _repo.SetSetting("print_engine", PrintEngineSetting);
        _repo.SetSetting("gdi_render_dpi", Math.Clamp(GdiRenderDpiSetting, 150, 600).ToString());
        UpdateConfigSummary();
        MessageBox.Show("Đã lưu cài đặt hệ thống!", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void OpenPrinterTestWindow(Window owner)
    {
        var dlg = new PrinterTestWindow(_repo, _printer, _winDriver) { Owner = owner };
        dlg.ShowDialog();
    }

    [RelayCommand]
    private void SaveClassStudentCount()
    {
        if (SelectedClassRow == null)
        {
            MessageBox.Show("Vui lòng chọn một lớp trong bảng!", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        _repo.UpdateClassStudentCount(SelectedClassRow.Id, EditClassStudentCount);
        RefreshRequesters();
        MessageBox.Show($"Đã cập nhật sĩ số lớp {SelectedClassRow.Name} thành {EditClassStudentCount} học sinh!", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    [RelayCommand]
    private void AddNewTeacher()
    {
        if (string.IsNullOrWhiteSpace(NewTeacherName))
        {
            MessageBox.Show("Vui lòng nhập họ và tên giáo viên!", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        _repo.UpsertRequester(new Requester
        {
            Name = NewTeacherName.Trim(),
            Type = "teacher",
            Department = string.IsNullOrWhiteSpace(NewTeacherDept) ? null : NewTeacherDept.Trim(),
            Active = 1
        });
        NewTeacherName = string.Empty;
        NewTeacherDept = string.Empty;
        RefreshRequesters();
        StatusMessage = "✅ Đã thêm giáo viên mới.";
    }

    [RelayCommand]
    private void DeleteSelectedTeacher()
    {
        if (SelectedTeacherRow == null) return;
        if (MessageBox.Show($"Xóa (ẩn) giáo viên '{SelectedTeacherRow.Name}'?", "Xác nhận", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
            return;
        SelectedTeacherRow.Active = 0;
        _repo.UpsertRequester(SelectedTeacherRow);
        RefreshRequesters();
        StatusMessage = $"Đã xóa giáo viên '{SelectedTeacherRow.Name}'.";
    }

    [RelayCommand]
    private void BackupDatabaseNow()
    {
        var (ok, res) = _backup.CreateDatabaseBackup();
        StatusMessage = ok ? $"💾 Đã sao lưu CSDL tại: {res}" : $"❌ {res}";
        if (ok)
            MessageBox.Show($"Đã sao lưu thành công tại:\n{res}", "Sao lưu CSDL", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ImportRequestersExcel(string path, string type)
    {
        var (_, msg) = _excel.ImportRequestersFromExcel(path, type);
        RefreshRequesters();
        StatusMessage = msg;
        MessageBox.Show(msg, "Nhập danh mục Excel", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ExportSampleExcel(string path, string type)
    {
        _excel.ExportSampleTemplate(path, type);
        MessageBox.Show($"Đã tạo file Excel mẫu tại:\n{path}", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void RestoreDatabase(string backupPath)
    {
        var (ok, msg) = _backup.RestoreDatabaseFromBackup(backupPath);
        if (ok)
        {
            _repo.InvalidateRequestersCache();
            LoadInitialData();
        }
        StatusMessage = msg;
        MessageBox.Show(msg, "Khôi phục CSDL", MessageBoxButton.OK, ok ? MessageBoxImage.Information : MessageBoxImage.Error);
    }

    private static void RunOnUi(Action action)
    {
        var disp = Application.Current?.Dispatcher;
        if (disp == null || disp.CheckAccess())
            action();
        else
            disp.Invoke(action);
    }
}
