using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Media.Imaging;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.Models;

namespace QuanLyInAn.Wpf.ViewModels;

public partial class MainViewModel : ObservableObject
{
    private readonly DatabaseService _db;
    private readonly Repository _repo;
    private readonly PricingService _pricing;
    private readonly StorageService _storage;
    private readonly PdfProcessingService _pdf;
    private readonly FastDocumentInspector _inspector;
    private readonly DocumentConverterService _converter;
    private readonly Win32PrintService _printer;
    private readonly ReceiptService _receipt;
    private readonly ExcelSyncService _excel;
    private readonly ReportService _reports;
    private readonly BackupService _backup;
    private readonly DeltaSyncService _deltaSync;

    public MainViewModel(
        DatabaseService db,
        Repository repo,
        PricingService pricing,
        StorageService storage,
        PdfProcessingService pdf,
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
            StatusMessage = $"Đã nhận {count} thay đổi mới từ máy khác.";
            RefreshAllDataAfterSync();
        });

        QueueItems.CollectionChanged += (_, _) => OnPropertyChanged(nameof(HasMultipleQueueItems));

        LoadInitialData();
    }

    // ==================== HEADER & STATUS ====================
    public string MachineNameDisplay => $"Máy: {DatabaseService.MachineName}";
    public string DatabasePathDisplay => _db.DatabasePath;

    [ObservableProperty]
    private string _statusMessage = "Sẵn sàng - Kéo thả tài liệu vào khung bên trái để bắt đầu.";

    [ObservableProperty]
    private string _syncBadgeText = "Chưa bật đồng bộ";

    public bool HasMultipleQueueItems => QueueItems.Count > 1;

    [ObservableProperty]
    private bool _isBusy;

    [ObservableProperty]
    private int _batchProgress;

    // ==================== TAB 1: IN ẤN & HÀNG ĐỢI ====================
    public ObservableCollection<PrintQueueItem> QueueItems { get; } = [];
    public ObservableCollection<WindowsPrinterInfo> Printers { get; } = [];
    public ObservableCollection<Requester> FilteredRequesters { get; } = [];
    public ObservableCollection<Requester> RecentRequesters { get; } = [];
    public ObservableCollection<Preset> Presets { get; } = [];

    [ObservableProperty]
    private PrintQueueItem? _selectedQueueItem;

    [ObservableProperty]
    private WindowsPrinterInfo? _selectedPrinter;

    [ObservableProperty]
    private Preset? _selectedPreset;

    [ObservableProperty]
    private string _requesterSearchText = string.Empty;

    [ObservableProperty]
    private Requester? _selectedRequester;

    [ObservableProperty]
    private string _relatedClassesText = string.Empty;

    [ObservableProperty]
    private string _selectedPaper = "A4";

    [ObservableProperty]
    private int _selectedDuplex = 1; // 0: 1 mat, 1: 2 mat dai, 2: 2 mat ngan

    [ObservableProperty]
    private string _selectedLayoutMode = "standard"; // standard, 2up, booklet

    [ObservableProperty]
    private int _selectedColor; // 0: den trang, 1: mau

    [ObservableProperty]
    private int _copies = 1;

    [ObservableProperty]
    private string _pageRange = string.Empty;

    [ObservableProperty]
    private int _coverMode;

    [ObservableProperty]
    private bool _isFree;

    [ObservableProperty]
    private string _overrideAmountText = string.Empty;

    [ObservableProperty]
    private string _noteText = string.Empty;

    [ObservableProperty]
    private string _totalCostAmountText = "0 đ";

    [ObservableProperty]
    private string _costDetailText = "0 tờ • Đơn giá 0 đ";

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
    private bool _directOfficePrint = true;

    [ObservableProperty]
    private bool _showOfficePreviewPrompt;

    // ==================== TAB 2: LỊCH SỬ IN ====================
    public ObservableCollection<PrintJob> HistoryJobs { get; } = [];
    public ObservableCollection<string> MachineFilterOptions { get; } = ["Tất cả máy"];

    [ObservableProperty]
    private string _historySearchText = string.Empty;

    [ObservableProperty]
    private string _historyPaidFilter = "all";

    [ObservableProperty]
    private string _historyMachineFilter = "Tất cả máy";

    [ObservableProperty]
    private PrintJob? _selectedHistoryJob;

    // ==================== TAB 3: BÁO CÁO & THU TIỀN ====================
    public ObservableCollection<RequesterReportRow> ReportRows { get; } = [];

    [ObservableProperty]
    private DashboardSummary _dashboard = new();

    [ObservableProperty]
    private string _reportTimeRange = "month";

    [ObservableProperty]
    private RequesterReportRow? _selectedReportRow;

    // ==================== TAB 4: BẢNG GIÁ ====================
    public ObservableCollection<PriceRule> PriceRules { get; } = [];

    [ObservableProperty]
    private string _pricingUnit = "sheet";

    // ==================== TAB 5: ĐỒNG BỘ DELTA SYNC ====================
    public ObservableCollection<string> SyncLogs { get; } = [];

    [ObservableProperty]
    private string _cloudSyncFolder = string.Empty;

    [ObservableProperty]
    private bool _cloudAutoSync = true;

    [ObservableProperty]
    private int _appliedSyncEventCount;

    // ==================== TAB 6: CÀI ĐẶT & DANH MỤC ====================
    public ObservableCollection<Requester> ManageRequesters { get; } = [];

    [ObservableProperty]
    private string _schoolNameSetting = "TRƯỜNG THPT BẮC ĐÔNG QUAN";

    [ObservableProperty]
    private string _storageDirSetting = @"D:\DeDaIn";

    [ObservableProperty]
    private string _excelPathSetting = @"D:\DeDaIn\TongHopInAn.xlsx";

    [ObservableProperty]
    private string _manageRequesterFilter = "all";

    [ObservableProperty]
    private string _newReqName = string.Empty;

    [ObservableProperty]
    private string _newReqType = "teacher";

    [ObservableProperty]
    private string _newReqDeptOrGrade = string.Empty;

    [ObservableProperty]
    private int _newReqStudentCount = 45;

    [ObservableProperty]
    private Requester? _selectedManageRequester;

    public string[] PaperOptions { get; } = ["A4", "A3", "A5", "Letter"];

    // ==================== INITIALIZATION ====================

    private void LoadInitialData()
    {
        RefreshPrinters();
        LoadPresets();
        RefreshRequesters();
        RefreshHistory();
        RefreshReports();
        LoadPriceRules();
        LoadSettingsAndSync();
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
        if (value != null && value.Type == "class" && value.StudentCount > 0)
        {
            Copies = value.StudentCount;
        }
        RecalculateCost();
    }

    partial void OnSelectedQueueItemChanged(PrintQueueItem? value)
    {
        if (value != null)
        {
            if (value.DetectedPaper is "A4" or "A3" or "A5" or "Letter")
                SelectedPaper = value.DetectedPaper;
            PreviewPageIndex = 1;
            PreviewTotalPages = value.PageCount;
            ShowOfficePreviewPrompt = value.IsOfficeFile && string.IsNullOrEmpty(value.PdfPath);
            _ = LoadPreviewPageAsync();
        }
        else
        {
            PreviewImage = null;
            PreviewTotalPages = 0;
            ShowOfficePreviewPrompt = false;
        }
        RecalculateCost();
    }

    partial void OnSelectedPresetChanged(Preset? value)
    {
        if (value == null) return;
        SelectedPaper = value.Paper;
        SelectedDuplex = value.Duplex == 2 ? 2 : (value.Duplex == 0 ? 0 : 1);
        SelectedLayoutMode = value.LayoutMode;
        SelectedColor = value.Color;
        CoverMode = value.CoverMode;
        RecalculateCost();
    }

    partial void OnSelectedPaperChanged(string value) => RecalculateCost();
    partial void OnSelectedDuplexChanged(int value) => RecalculateCost();
    partial void OnSelectedLayoutModeChanged(string value) => RecalculateCost();
    partial void OnSelectedColorChanged(int value) => RecalculateCost();
    partial void OnCopiesChanged(int value) => RecalculateCost();
    partial void OnIsFreeChanged(bool value) => RecalculateCost();
    partial void OnOverrideAmountTextChanged(string value) => RecalculateCost();

    partial void OnHistorySearchTextChanged(string value) => RefreshHistory();
    partial void OnHistoryPaidFilterChanged(string value) => RefreshHistory();
    partial void OnHistoryMachineFilterChanged(string value) => RefreshHistory();
    partial void OnReportTimeRangeChanged(string value) => RefreshReports();
    partial void OnManageRequesterFilterChanged(string value) => RefreshManageRequesters();

    // ==================== TAB 1 COMMANDS ====================

    [RelayCommand]
    private void RefreshPrinters()
    {
        Printers.Clear();
        foreach (var p in _printer.ListWindowsPrinters(forceRefresh: true))
            Printers.Add(p);
        SelectedPrinter = Printers.FirstOrDefault(p => p.IsDefault) ?? Printers.FirstOrDefault();
    }

    private void LoadPresets()
    {
        Presets.Clear();
        foreach (var p in _repo.GetPresets())
            Presets.Add(p);
    }

    public void RefreshRequesters()
    {
        FilterRequesters();
        RecentRequesters.Clear();
        foreach (var r in _repo.GetRecentRequesters(3))
            RecentRequesters.Add(r);
        RefreshManageRequesters();
    }

    private void FilterRequesters()
    {
        FilteredRequesters.Clear();
        foreach (var r in _repo.SearchRequesters(RequesterSearchText))
            FilteredRequesters.Add(r);
    }

    [RelayCommand]
    private void SelectRecentRequester(Requester? req)
    {
        if (req == null) return;
        SelectedRequester = FilteredRequesters.FirstOrDefault(r => r.Id == req.Id) ?? req;
    }

    public async Task AddFilesToQueueAsync(IEnumerable<string> filePaths)
    {
        var files = filePaths.Where(File.Exists).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (files.Count == 0) return;

        var sw = Stopwatch.StartNew();
        var inspected = await Task.Run(() => files
            .Where(f => !QueueItems.Any(q => string.Equals(q.FilePath, f, StringComparison.OrdinalIgnoreCase)))
            .Select(f =>
            {
                var info = _inspector.InspectFast(f);
                string ext = Path.GetExtension(f).ToLowerInvariant();
                string pdfPath = ext == ".pdf" ? f : string.Empty;

                // Images convert locally via PDFsharp in <15ms without Office
                if (FastDocumentInspector.IsImageFile(f))
                {
                    var (ok, outPdf, pages, _) = _converter.ConvertToPdf(f);
                    if (ok)
                    {
                        pdfPath = outPdf;
                        info = info with { PageCount = pages, NeedsPdfForPreview = false };
                    }
                }

                return (File: f, Ext: ext, Info: info, PdfPath: pdfPath);
            })
            .ToList());

        foreach (var entry in inspected)
        {
            string status = entry.Info.IsOfficeFile
                ? "Sẵn sàng in"
                : "Sẵn sàng";

            var item = new PrintQueueItem
            {
                FilePath = entry.File,
                Title = Path.GetFileNameWithoutExtension(entry.File),
                FileType = entry.Ext.TrimStart('.'),
                IsOfficeFile = entry.Info.IsOfficeFile,
                PdfPath = entry.PdfPath,
                PageCount = entry.Info.PageCount,
                IsExactPageCount = entry.Info.IsExactPageCount,
                DetectedPaper = entry.Info.PaperSize,
                IsReady = true,
                StatusText = status
            };
            QueueItems.Add(item);
            SelectedQueueItem ??= item;
        }

        sw.Stop();
        if (SelectedQueueItem != null)
        {
            PreviewPageIndex = 1;
            PreviewTotalPages = SelectedQueueItem.PageCount;
            ShowOfficePreviewPrompt = SelectedQueueItem.IsOfficeFile && string.IsNullOrEmpty(SelectedQueueItem.PdfPath);
            if (!string.IsNullOrEmpty(SelectedQueueItem.PdfPath))
                await LoadPreviewPageAsync();
        }

        RecalculateCost();
        StatusMessage = $"Đã thêm {inspected.Count} tài liệu vào danh sách chờ in.";
    }

    [RelayCommand]
    private async Task GeneratePreviewForSelectedAsync()
    {
        var item = SelectedQueueItem;
        if (item == null || !item.IsOfficeFile) return;

        IsBusy = true;
        item.StatusText = "Đang tạo PDF xem trước...";
        ShowOfficePreviewPrompt = false;

        var (ok, pdfPath, pages, err) = await Task.Run(() => _converter.ConvertToPdf(item.FilePath));
        string paper = ok ? await Task.Run(() => _pdf.DetectPdfPaperSize(pdfPath)) : item.DetectedPaper;

        IsBusy = false;
        if (ok)
        {
            item.PdfPath = pdfPath;
            item.PageCount = pages;
            item.IsExactPageCount = true;
            item.DetectedPaper = paper;
            item.StatusText = "Sẵn sàng (đã có PDF)";
            PreviewPageIndex = 1;
            PreviewTotalPages = pages;
            RecalculateCost();
            await LoadPreviewPageAsync();
            StatusMessage = $"Đã tạo xem trước cho [{item.Title}] ({pages} trang).";
        }
        else
        {
            ShowOfficePreviewPrompt = true;
            item.StatusText = "Sẵn sàng in";
            StatusMessage = $"Không thể tạo xem trước: {err}";
        }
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
    private void ZoomInPreview() => PreviewZoom = Math.Min(2.5, PreviewZoom + 0.2);

    [RelayCommand]
    private void ZoomOutPreview() => PreviewZoom = Math.Max(0.5, PreviewZoom - 0.2);

    private async Task LoadPreviewPageAsync()
    {
        var item = SelectedQueueItem;
        if (item == null || !item.IsReady || string.IsNullOrEmpty(item.PdfPath))
        {
            PreviewImage = null;
            return;
        }

        int pageIdx = Math.Max(0, PreviewPageIndex - 1);
        try
        {
            byte[] pngBytes = await Task.Run(() => _pdf.RenderPageToPngBytes(item.PdfPath, pageIdx, 130));
            using var ms = new MemoryStream(pngBytes);
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = ms;
            bmp.EndInit();
            bmp.Freeze();
            PreviewImage = bmp;
        }
        catch
        {
            PreviewImage = null;
        }
    }

    public void RecalculateCost()
    {
        int pages = SelectedQueueItem?.PageCount ?? 1;
        bool isBooklet = SelectedLayoutMode == "booklet";
        int nup = SelectedLayoutMode == "2up" ? 2 : 1;

        var cost = _pricing.CalculatePrintCost(
            pagesCount: pages,
            copies: Math.Max(1, Copies),
            printerId: null,
            paper: SelectedPaper,
            duplex: isBooklet ? 3 : SelectedDuplex,
            color: SelectedColor,
            isBooklet: isBooklet,
            nup: nup);

        double finalAmount = IsFree
            ? 0
            : (double.TryParse(OverrideAmountText.Replace(",", "").Replace(".", "").Trim(), out double ov) ? ov : cost.Amount);

        string unitLabel = cost.UnitType == "page" ? "mặt" : "tờ";
        TotalCostAmountText = $"{finalAmount:N0} đ";
        CostDetailText = IsFree
            ? $"{cost.TotalSheets:N0} tờ ({cost.TotalSides:N0} mặt) • Miễn phí"
            : $"{cost.TotalSheets:N0} tờ ({cost.TotalSides:N0} mặt) • {cost.UnitPrice:N0} đ/{unitLabel}";
    }

    [RelayCommand]
    private async Task PrintQuickSelectedAsync()
    {
        if (SelectedQueueItem == null || !SelectedQueueItem.IsReady)
        {
            StatusMessage = "Vui lòng chọn tài liệu trong danh sách để in.";
            return;
        }
        await ProcessSingleQueueItemAsync(SelectedQueueItem, mode: "quick");
    }

    [RelayCommand]
    private async Task PrintBatchAllAsync()
    {
        var readyItems = QueueItems.Where(q => q.IsReady).ToList();
        if (readyItems.Count == 0)
        {
            StatusMessage = "Chưa có tài liệu nào trong danh sách chờ in.";
            return;
        }

        IsBusy = true;
        BatchProgress = 0;
        int done = 0;

        foreach (var item in readyItems)
        {
            await ProcessSingleQueueItemAsync(item, mode: "quick", removeFromQueue: false);
            done++;
            BatchProgress = (int)(done * 100.0 / readyItems.Count);
        }

        foreach (var item in readyItems)
            QueueItems.Remove(item);
        SelectedQueueItem = QueueItems.FirstOrDefault();

        IsBusy = false;
        StatusMessage = $"✅ Đã in hàng loạt xong {done}/{readyItems.Count} tài liệu!";
    }

    [RelayCommand]
    private async Task OpenWindowsPrintDialogAsync()
    {
        if (SelectedQueueItem == null || !SelectedQueueItem.IsReady)
        {
            StatusMessage = "Vui lòng chọn tài liệu trước.";
            return;
        }
        await ProcessSingleQueueItemAsync(SelectedQueueItem, mode: "dialog");
    }

    [RelayCommand]
    private async Task SaveWithoutPrintingAsync()
    {
        if (SelectedQueueItem == null || !SelectedQueueItem.IsReady)
        {
            StatusMessage = "Vui lòng chọn tài liệu để ghi sổ.";
            return;
        }
        await ProcessSingleQueueItemAsync(SelectedQueueItem, mode: "record_only");
    }

    private async Task ProcessSingleQueueItemAsync(PrintQueueItem item, string mode, bool removeFromQueue = true)
    {
        if (SelectedPrinter == null && mode == "quick")
        {
            StatusMessage = "Chưa phát hiện máy in Windows nào.";
            return;
        }

        IsBusy = true;
        string printerName = SelectedPrinter?.WindowsName ?? "Ghi sổ thủ công";
        string reqName = SelectedRequester?.Name ?? "Khác";
        string reqType = SelectedRequester?.Type ?? "other";
        bool isBooklet = SelectedLayoutMode == "booklet";
        int nup = SelectedLayoutMode == "2up" ? 2 : 1;

        if (mode == "quick")
        {
            bool canDirectOffice = item.IsOfficeFile
                && DirectOfficePrint
                && SelectedLayoutMode == "standard"
                && CoverMode == 0;

            bool printedDirect = false;
            if (canDirectOffice)
            {
                var (directOk, exactPages, directMsg) = await Task.Run(() =>
                    _printer.PrintOfficeDirect(item.FilePath, printerName, Math.Max(1, Copies), PageRange));

                if (directOk)
                {
                    printedDirect = true;
                    if (exactPages > 0)
                    {
                        item.PageCount = exactPages;
                        item.IsExactPageCount = true;
                    }
                }
            }

            if (!printedDirect)
            {
                if (string.IsNullOrEmpty(item.PdfPath))
                {
                    var (convOk, convPdf, convPages, convErr) = await Task.Run(() => _converter.ConvertToPdf(item.FilePath));
                    if (!convOk)
                    {
                        IsBusy = false;
                        StatusMessage = $"❌ {convErr}";
                        MessageBox.Show(convErr, "Lỗi chuyển file", MessageBoxButton.OK, MessageBoxImage.Error);
                        return;
                    }
                    item.PdfPath = convPdf;
                    item.PageCount = convPages;
                    item.IsExactPageCount = true;
                }

                var (ok, msg) = await Task.Run(() => _printer.PrintPdfSilent(
                    item.PdfPath,
                    printerName,
                    copies: Math.Max(1, Copies),
                    duplex: SelectedDuplex,
                    color: SelectedColor,
                    paper: SelectedPaper,
                    layoutMode: SelectedLayoutMode,
                    coverMode: CoverMode,
                    pageRange: PageRange));

                if (!ok)
                {
                    IsBusy = false;
                    StatusMessage = $"❌ {msg}";
                    MessageBox.Show(msg, "Lỗi in ấn", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }
        }
        else if (mode == "dialog")
        {
            string target = !string.IsNullOrEmpty(item.PdfPath) ? item.PdfPath : item.FilePath;
            var (ok, msg) = _printer.OpenWindowsPrintDialog(target, SelectedPrinter?.WindowsName);
            if (!ok)
            {
                IsBusy = false;
                StatusMessage = $"❌ {msg}";
                return;
            }
        }

        var cost = _pricing.CalculatePrintCost(
            pagesCount: item.PageCount,
            copies: Math.Max(1, Copies),
            paper: SelectedPaper,
            duplex: isBooklet ? 3 : SelectedDuplex,
            color: SelectedColor,
            isBooklet: isBooklet,
            nup: nup);

        double? overrideVal = double.TryParse(OverrideAmountText.Replace(",", "").Replace(".", "").Trim(), out double ov) ? ov : null;
        double finalAmount = IsFree ? 0 : (overrideVal ?? cost.Amount);

        var (savedOrig, savedPdf) = await Task.Run(() =>
            _storage.OrganizeAndSaveFiles(item.FilePath, item.PdfPath, reqType, reqName, Math.Max(1, Copies), item.Title));

        var job = new PrintJob
        {
            Title = item.Title,
            FileType = item.FileType,
            OriginalFilePath = item.FilePath,
            RequesterId = SelectedRequester?.Id,
            RequesterName = reqName,
            RequesterType = reqType,
            RelatedClasses = string.IsNullOrWhiteSpace(RelatedClassesText) ? null : RelatedClassesText.Trim(),
            Pages = item.PageCount,
            PageRange = string.IsNullOrWhiteSpace(PageRange) ? null : PageRange.Trim(),
            Copies = Math.Max(1, Copies),
            Sheets = cost.TotalSheets,
            PrinterName = printerName,
            OriginalPaper = item.DetectedPaper,
            Paper = SelectedPaper,
            Duplex = isBooklet ? 3 : SelectedDuplex,
            Color = SelectedColor,
            LayoutMode = SelectedLayoutMode,
            CoverMode = CoverMode,
            UnitPrice = cost.UnitPrice,
            Amount = finalAmount,
            AmountOverride = overrideVal,
            IsFree = IsFree ? 1 : 0,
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

        IsBusy = false;
        StatusMessage = $"✅ Đã lưu sổ [{job.Title}] ({job.Sheets} tờ - {job.Amount:N0} đ).";
    }

    // ==================== TAB 2: LỊCH SỬ IN ====================

    [RelayCommand]
    public void RefreshHistory()
    {
        var machines = _repo.GetDistinctMachines();
        string curMachine = HistoryMachineFilter;
        MachineFilterOptions.Clear();
        MachineFilterOptions.Add("Tất cả máy");
        foreach (string m in machines)
            MachineFilterOptions.Add(m);
        if (!MachineFilterOptions.Contains(curMachine))
            HistoryMachineFilter = "Tất cả máy";

        string machineParam = HistoryMachineFilter == "Tất cả máy" ? "all" : HistoryMachineFilter;
        HistoryJobs.Clear();
        foreach (var j in _repo.GetPrintJobs(HistorySearchText, HistoryPaidFilter, machineParam, 500))
            HistoryJobs.Add(j);
    }

    [RelayCommand]
    private void MarkSelectedHistoryJobPaid()
    {
        if (SelectedHistoryJob == null) return;
        _repo.MarkJobsPaid(jobIds: [SelectedHistoryJob.Id]);
        _ = Task.Run(() => _excel.ExportFullExcel());
        RefreshHistory();
        RefreshReports();
        StatusMessage = $"Đã đánh dấu đã thu tiền lượt in #{SelectedHistoryJob.Id}.";
    }

    [RelayCommand]
    private void CancelSelectedHistoryJob()
    {
        if (SelectedHistoryJob == null) return;
        _repo.UpdateJobStatus(SelectedHistoryJob.Id, "cancelled");
        _ = Task.Run(() => _excel.ExportFullExcel());
        RefreshHistory();
        RefreshReports();
        StatusMessage = $"Đã hủy lượt in #{SelectedHistoryJob.Id}.";
    }

    [RelayCommand]
    private void OpenSelectedHistoryFile()
    {
        var path = SelectedHistoryJob?.PdfPath;
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            path = SelectedHistoryJob?.SavedPath;

        if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        else
            StatusMessage = "Không tìm thấy file lưu trữ trên máy này.";
    }

    // ==================== TAB 3: BÁO CÁO & THU TIỀN ====================

    [RelayCommand]
    public void RefreshReports()
    {
        Dashboard = _reports.GetDashboardSummary();
        ReportRows.Clear();
        foreach (var row in _reports.GetReportByRequesters(ReportTimeRange))
            ReportRows.Add(row);
    }

    [RelayCommand]
    private void MarkSelectedRequesterPaid()
    {
        if (SelectedReportRow == null) return;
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
            StatusMessage = "Vui lòng chọn một giáo viên hoặc lớp trong bảng.";
            return;
        }

        var jobs = _reports.GetJobsForRequester(SelectedReportRow.Id, unpaidOnly: true);
        if (jobs.Count == 0)
            jobs = _reports.GetJobsForRequester(SelectedReportRow.Id, unpaidOnly: false);

        if (jobs.Count == 0)
        {
            StatusMessage = "Không có lượt in nào để xuất phiếu thu.";
            return;
        }

        string dir = Path.Combine(_storage.GetStorageBaseDir(), "PhieuThu");
        Directory.CreateDirectory(dir);
        string safeName = QuanLyInAn.Core.Helpers.TextHelper.SanitizeFilename(SelectedReportRow.Name, true, 40);
        string pdfPath = Path.Combine(dir, $"PhieuThu_{safeName}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf");

        _receipt.GenerateReceiptPdf(
            SelectedReportRow.Name,
            SelectedReportRow.Type,
            SelectedReportRow.DeptOrGrade,
            jobs,
            pdfPath,
            SchoolNameSetting);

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
    private void SavePriceRules()
    {
        _repo.SetSetting("pricing_unit", PricingUnit);
        foreach (var rule in PriceRules)
            _repo.UpdatePriceRule(rule, emitSyncEvent: true);
        RecalculateCost();
        StatusMessage = "✅ Đã lưu cấu hình bảng giá và đồng bộ lên các máy khác.";
    }

    [RelayCommand]
    private void ResetPriceRules()
    {
        _repo.ResetDefaultPriceRules();
        LoadPriceRules();
        RecalculateCost();
        StatusMessage = "Đã khôi phục bảng giá mặc định.";
    }

    // ==================== TAB 5: ĐỒNG BỘ NHIỀU MÁY ====================

    private void LoadSettingsAndSync()
    {
        SchoolNameSetting = _repo.GetSetting("school_name", "TRƯỜNG THPT BẮC ĐÔNG QUAN");
        StorageDirSetting = _repo.GetSetting("storage_dir", @"D:\DeDaIn");
        ExcelPathSetting = _repo.GetSetting("excel_path", @"D:\DeDaIn\TongHopInAn.xlsx");
        CloudSyncFolder = _deltaSync.GetCloudFolder();
        CloudAutoSync = _deltaSync.IsAutoSyncEnabled();
        AppliedSyncEventCount = _deltaSync.GetAppliedEventCount();
        UpdateSyncBadge();
    }

    private void UpdateSyncBadge()
    {
        if (string.IsNullOrWhiteSpace(CloudSyncFolder) || !Directory.Exists(CloudSyncFolder))
            SyncBadgeText = "Chưa bật đồng bộ";
        else if (CloudAutoSync)
            SyncBadgeText = "Tự động đồng bộ: Bật";
        else
            SyncBadgeText = "Đồng bộ thủ công";
    }

    partial void OnCloudAutoSyncChanged(bool value)
    {
        _deltaSync.SetAutoSyncEnabled(value);
        UpdateSyncBadge();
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
        StatusMessage = "Đã lưu thư mục đồng bộ.";
    }

    [RelayCommand]
    private async Task SyncNowAsync()
    {
        SaveCloudSyncSettings();
        IsBusy = true;
        var (ok, count, msg) = await Task.Run(() => _deltaSync.SyncNow());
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
        var (_, count, msg) = await Task.Run(() => _deltaSync.ExportAllLocalDataToCloud());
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
        StatusMessage = "✅ Đã lưu cài đặt hệ thống.";
    }

    private void RefreshManageRequesters()
    {
        ManageRequesters.Clear();
        var all = _repo.GetCachedRequesters(activeOnly: true);
        if (ManageRequesterFilter != "all")
            all = all.Where(r => r.Type == ManageRequesterFilter).ToList();
        foreach (var r in all)
            ManageRequesters.Add(r);
    }

    [RelayCommand]
    private void AddRequester()
    {
        if (string.IsNullOrWhiteSpace(NewReqName))
        {
            StatusMessage = "Vui lòng nhập tên giáo viên hoặc lớp.";
            return;
        }

        int? grade = null;
        string? dept = null;
        if (NewReqType == "class")
        {
            if (int.TryParse(NewReqDeptOrGrade.Trim(), out int g)) grade = g;
        }
        else
        {
            dept = string.IsNullOrWhiteSpace(NewReqDeptOrGrade) ? null : NewReqDeptOrGrade.Trim();
        }

        _repo.UpsertRequester(new Requester
        {
            Name = NewReqName.Trim(),
            Type = NewReqType,
            Department = dept,
            Grade = grade,
            StudentCount = NewReqType == "class" ? NewReqStudentCount : 0,
            Active = 1
        });

        NewReqName = string.Empty;
        NewReqDeptOrGrade = string.Empty;
        RefreshRequesters();
        StatusMessage = "✅ Đã thêm người yêu cầu mới.";
    }

    [RelayCommand]
    private void DeactivateSelectedRequester()
    {
        if (SelectedManageRequester == null) return;
        SelectedManageRequester.Active = 0;
        _repo.UpsertRequester(SelectedManageRequester);
        RefreshRequesters();
        StatusMessage = $"Đã ẩn [{SelectedManageRequester.Name}].";
    }

    [RelayCommand]
    private void BackupDatabaseNow()
    {
        var (ok, res) = _backup.CreateDatabaseBackup();
        StatusMessage = ok ? $"Đã sao lưu dữ liệu tại: {res}" : $"Lỗi sao lưu: {res}";
        if (ok)
            MessageBox.Show($"Đã sao lưu dữ liệu thành công tại:\n{res}", "Sao lưu dữ liệu", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ImportRequestersExcel(string path, string type)
    {
        var (count, msg) = _excel.ImportRequestersFromExcel(path, type);
        RefreshRequesters();
        StatusMessage = msg;
        MessageBox.Show(msg, "Nhập danh mục Excel", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    public void ExportSampleExcel(string path, string type)
    {
        _excel.ExportSampleTemplate(path, type);
        StatusMessage = $"Đã xuất file mẫu tại: {path}";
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
