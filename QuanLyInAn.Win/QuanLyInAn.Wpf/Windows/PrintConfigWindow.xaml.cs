using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.Helpers;
using QuanLyInAn.Wpf.Models;

namespace QuanLyInAn.Wpf.Windows;

public partial class PrintConfigWindow : Window
{
    private readonly Repository _repo;
    private readonly WinDriverService _winDriver;
    private readonly string _printerName;
    private PrinterCapabilities _caps = new();
    private byte[]? _devModeBytes;
    private bool _isInitializing = true;

    public PrintConfigModel ResultConfig { get; private set; }
    public event Action? PresetsChanged;

    public PrintConfigWindow(
        Repository repo,
        WinDriverService winDriver,
        PrintConfigModel initialConfig)
    {
        InitializeComponent();
        WindowsPlatformHelper.FitWindowToWorkArea(this, 860, 720);
        WindowsPlatformHelper.ApplyNativeChrome(this);
        _repo = repo;
        _winDriver = winDriver;
        ResultConfig = initialConfig.Clone();
        _printerName = ResultConfig.PrinterName;
        _devModeBytes = ResultConfig.DevModeBytes ?? WinDriverService.DeserializeDevMode(ResultConfig.DevModeB64);

        LoadPrinterDriverData();
        LoadPresetsToCombo();
        ApplyConfigToUi(ResultConfig);
        _isInitializing = false;
        UpdateSummaryLabel();
    }

    private void LoadPrinterDriverData()
    {
        if (string.IsNullOrWhiteSpace(_printerName))
        {
            TxtPrinterName.Text = "🖨️ Máy in: (Chưa chọn máy in)";
            TxtDriverCaps.Text = "Không có thông tin máy in.";
            PopulateFallbackCombos();
            return;
        }

        TxtPrinterName.Text = $"🖨️ Máy in: {_printerName}";
        _caps = _winDriver.GetPrinterCapabilities(_printerName);
        if (_devModeBytes == null)
            _devModeBytes = _caps.DefaultDevModeBytes ?? _winDriver.GetDefaultDevModeBytes(_printerName);

        string dupTxt = _caps.DuplexSupported ? "2 mặt ✓" : "1 mặt";
        string colTxt = _caps.ColorSupported ? "In màu ✓" : "Đen trắng";
        string stpTxt = _caps.StapleSupported ? "Dập ghim ✓" : "Không báo ghim";
        TxtDriverCaps.Text = $"Driver: {_caps.DriverName} | Cổng: {_caps.PortName} | Trạng thái: {_caps.StatusText} | {dupTxt} | {colTxt} | {stpTxt} | Tối đa {_caps.MaxCopies} bản";

        UpdateDriverBadge();

        // Populate Papers
        CbPaper.Items.Clear();
        if (_caps.Papers.Count > 0)
        {
            foreach (var p in _caps.Papers)
                CbPaper.Items.Add(p);
        }
        else
        {
            CbPaper.Items.Add(new DriverPaperInfo { Code = 9, Name = "A4", Canonical = "A4" });
            CbPaper.Items.Add(new DriverPaperInfo { Code = 8, Name = "A3", Canonical = "A3" });
            CbPaper.Items.Add(new DriverPaperInfo { Code = 11, Name = "A5", Canonical = "A5" });
            CbPaper.Items.Add(new DriverPaperInfo { Code = 1, Name = "Letter", Canonical = "Letter" });
        }

        // Populate Trays & Cover Trays
        CbTray.Items.Clear();
        CbCoverTray.Items.Clear();
        CbTray.Items.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động (Auto Tray)" });
        CbCoverTray.Items.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động / Khay 2 mặc định" });
        if (_caps.Bins.Count > 0)
        {
            foreach (var b in _caps.Bins)
            {
                CbTray.Items.Add(b);
                CbCoverTray.Items.Add(b);
            }
        }
        else
        {
            CbTray.Items.Add(new DriverBinInfo { Code = 1, Name = "Khay 1 (Tray 1)" });
            CbTray.Items.Add(new DriverBinInfo { Code = 2, Name = "Khay 2 (Tray 2)" });
            CbTray.Items.Add(new DriverBinInfo { Code = 4, Name = "Khay tay (Bypass)" });
            CbCoverTray.Items.Add(new DriverBinInfo { Code = 1, Name = "Khay 1 (Tray 1)" });
            CbCoverTray.Items.Add(new DriverBinInfo { Code = 2, Name = "Khay 2 (Tray 2)" });
            CbCoverTray.Items.Add(new DriverBinInfo { Code = 4, Name = "Khay tay (Bypass)" });
        }

        // Populate Media Types
        CbMediaType.Items.Clear();
        CbMediaType.Items.Add(new DriverMediaTypeInfo { Code = 0, Name = "📄 Mặc định Driver" });
        foreach (var m in _caps.MediaTypes)
            CbMediaType.Items.Add(m);

        // Populate DPI
        CbDpi.Items.Clear();
        CbDpi.Items.Add(new DriverResolutionInfo { XDpi = 0, YDpi = 0, Label = "⚙️ Mặc định Driver" });
        foreach (var r in _caps.Resolutions)
            CbDpi.Items.Add(r);
    }

    private void PopulateFallbackCombos()
    {
        CbPaper.Items.Add(new DriverPaperInfo { Code = 9, Name = "A4", Canonical = "A4" });
        CbPaper.Items.Add(new DriverPaperInfo { Code = 8, Name = "A3", Canonical = "A3" });
        CbTray.Items.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động" });
        CbCoverTray.Items.Add(new DriverBinInfo { Code = 0, Name = "🔄 Tự động" });
        CbMediaType.Items.Add(new DriverMediaTypeInfo { Code = 0, Name = "📄 Mặc định Driver" });
        CbDpi.Items.Add(new DriverResolutionInfo { XDpi = 0, YDpi = 0, Label = "⚙️ Mặc định Driver" });
    }

    private void UpdateDriverBadge()
    {
        bool custom = !string.IsNullOrWhiteSpace(_printerName) && _winDriver.HasCustomDriverExtra(_printerName, _devModeBytes);
        if (custom)
        {
            TxtDriverBadge.Text = "✨ Đã tùy chỉnh sâu Driver";
            TxtDriverBadge.Foreground = new SolidColorBrush(Color.FromRgb(107, 33, 168));
            BadgeDriver.Background = new SolidColorBrush(Color.FromRgb(243, 232, 255));
        }
        else
        {
            TxtDriverBadge.Text = "Mặc định Driver";
            TxtDriverBadge.Foreground = new SolidColorBrush(Color.FromRgb(51, 65, 85));
            BadgeDriver.Background = new SolidColorBrush(Color.FromRgb(226, 232, 240));
        }
    }

    private void LoadPresetsToCombo()
    {
        _isInitializing = true;
        CbPresets.Items.Clear();
        CbPresets.Items.Add(new Preset { Id = 0, Name = "-- Chọn mẫu cấu hình --" });
        foreach (var p in _repo.GetPresets())
            CbPresets.Items.Add(p);
        CbPresets.SelectedIndex = 0;
        _isInitializing = false;
    }

    private void ApplyConfigToUi(PrintConfigModel cfg)
    {
        _isInitializing = true;
        SelectComboByTag(CbOrigPaper, cfg.OriginalPaper);
        SelectPaper(cfg.PaperCode, cfg.Paper);
        SelectTray(CbTray, cfg.TrayCode, cfg.Tray);
        SelectTray(CbCoverTray, cfg.CoverTrayCode, "");
        SelectMediaType(cfg.MediaType);
        SelectDpi(cfg.ResolutionDpi);
        SelectComboByTag(CbOrientation, cfg.Orientation);
        SelectComboByTag(CbScaleMode, cfg.ScaleMode);
        TxtScalePercent.Text = Math.Clamp(cfg.ScalePercent, 25, 400).ToString();
        TxtScalePercent.IsEnabled = cfg.ScaleMode == "custom";

        SelectComboByTag(CbColor, cfg.Color.ToString());
        SelectComboByTag(CbDuplex, cfg.Duplex.ToString());
        TxtCopies.Text = Math.Max(1, cfg.Copies).ToString();
        ChkCollate.IsChecked = cfg.Collate;
        SelectComboByTag(CbPrintEngine, cfg.PrintEngine);
        SelectComboByTag(CbLayoutMode, cfg.LayoutMode);
        SelectComboByTag(CbStaple, cfg.Staple.ToString());
        SelectComboByTag(CbCoverMode, cfg.CoverMode.ToString());
        SelectComboByTag(CbCoverDuplex, cfg.CoverDuplex.ToString());
        UpdateCoverControlsEnabled();
        _isInitializing = false;
        UpdateDriverBadge();
        UpdateSummaryLabel();
    }

    private PrintConfigModel CollectConfigFromUi(bool syncDevMode = true)
    {
        var pItem = CbPaper.SelectedItem as DriverPaperInfo;
        var tItem = CbTray.SelectedItem as DriverBinInfo;
        var ctItem = CbCoverTray.SelectedItem as DriverBinInfo;
        var mItem = CbMediaType.SelectedItem as DriverMediaTypeInfo;
        var dItem = CbDpi.SelectedItem as DriverResolutionInfo;

        string scaleMode = GetSelectedTag(CbScaleMode, "fit");
        int scalePct = int.TryParse(TxtScalePercent.Text.Trim(), out int sp) ? Math.Clamp(sp, 25, 400) : 100;
        int copies = int.TryParse(TxtCopies.Text.Trim(), out int cp) ? Math.Clamp(cp, 1, 2000) : 1;
        int paperCode = pItem?.Code ?? 9;
        int trayCode = tItem?.Code ?? 0;
        int mediaType = mItem?.Code ?? 0;
        int resolutionDpi = dItem?.XDpi ?? 0;
        int color = int.TryParse(GetSelectedTag(CbColor, "0"), out int c) ? c : 0;
        int duplex = int.TryParse(GetSelectedTag(CbDuplex, "1"), out int d) ? d : 1;
        int staple = int.TryParse(GetSelectedTag(CbStaple, "0"), out int st) ? st : 0;
        bool collate = ChkCollate.IsChecked == true;
        string orientation = GetSelectedTag(CbOrientation, "auto");

        byte[]? syncedDm = _devModeBytes;
        string driverSummary = "";
        if (syncDevMode && !string.IsNullOrWhiteSpace(_printerName))
        {
            syncedDm = _winDriver.UpdateDevModeBytes(_printerName, _devModeBytes, new DevModeOverrides
            {
                PaperCode = paperCode > 0 ? paperCode : null,
                TrayCode = trayCode > 0 ? trayCode : null,
                MediaType = mediaType > 0 ? mediaType : null,
                ResolutionDpi = resolutionDpi > 0 ? resolutionDpi : null,
                Color = color,
                Duplex = duplex,
                Copies = copies,
                Collate = collate,
                Staple = staple,
                Orientation = orientation is "portrait" or "landscape" ? orientation : null
            }) ?? _devModeBytes;
            driverSummary = _winDriver.FormatDriverSummary(_printerName, syncedDm, _caps);
        }

        return new PrintConfigModel
        {
            PrinterName = _printerName,
            OriginalPaper = GetSelectedTag(CbOrigPaper, "auto"),
            Paper = pItem?.Canonical ?? "A4",
            PaperCode = paperCode,
            FitToPaper = scaleMode is "fit" or "shrink",
            ScaleMode = scaleMode,
            ScalePercent = scalePct,
            Color = color,
            Duplex = duplex,
            Copies = copies,
            Collate = collate,
            LayoutMode = GetSelectedTag(CbLayoutMode, "standard"),
            Staple = staple,
            CoverMode = int.TryParse(GetSelectedTag(CbCoverMode, "0"), out int cv) ? cv : 0,
            Tray = tItem != null && tItem.Code > 0 ? tItem.Name : "auto",
            TrayCode = trayCode,
            CoverTrayCode = ctItem?.Code ?? 0,
            CoverDuplex = int.TryParse(GetSelectedTag(CbCoverDuplex, "0"), out int cd) ? cd : 0,
            MediaType = mediaType,
            ResolutionDpi = resolutionDpi,
            Orientation = orientation,
            PrintEngine = GetSelectedTag(CbPrintEngine, "gdi"),
            DevModeBytes = syncedDm,
            DevModeB64 = syncDevMode ? WinDriverService.SerializeDevMode(syncedDm) : "",
            DriverSummary = driverSummary
        };
    }

    private void BtnNativePrefs_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_printerName))
        {
            MessageBox.Show("Chưa chọn máy in.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var cfg = CollectConfigFromUi(syncDevMode: false);
        byte[]? prepared = _winDriver.UpdateDevModeBytes(_printerName, _devModeBytes, new DevModeOverrides
        {
            PaperCode = cfg.PaperCode,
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

        nint hwnd = new WindowInteropHelper(this).Handle;
        var res = _winDriver.OpenDriverPreferencesModal(_printerName, hwnd, prepared);
        if (res == null) return;

        _devModeBytes = res.DevModeBytes;
        cfg.DevModeBytes = res.DevModeBytes;
        cfg.DevModeB64 = res.DevModeB64;
        cfg.Paper = res.Parsed.CanonicalPaper;
        cfg.PaperCode = res.Parsed.PaperCode;
        cfg.TrayCode = res.Parsed.TrayCode;
        cfg.MediaType = res.Parsed.MediaType;
        cfg.ResolutionDpi = res.Parsed.ResolutionDpi;
        cfg.Color = res.Parsed.Color;
        cfg.Duplex = res.Parsed.Duplex;
        cfg.Copies = res.Parsed.Copies;
        cfg.Collate = res.Parsed.Collate;
        cfg.Staple = res.Parsed.Staple;
        if (res.Parsed.Orientation is "portrait" or "landscape")
            cfg.Orientation = res.Parsed.Orientation;

        ApplyConfigToUi(cfg);
    }

    private void BtnDeviceProps_Click(object sender, RoutedEventArgs e) => WinDriverService.OpenPrinterDeviceSettings(_printerName);
    private void BtnOpenQueue_Click(object sender, RoutedEventArgs e) => WinDriverService.OpenPrinterQueue(_printerName);

    private void BtnResetDriver_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_printerName)) return;
        _devModeBytes = _winDriver.GetDefaultDevModeBytes(_printerName);
        if (_devModeBytes != null)
        {
            var parsed = WinDriverService.ParseDevModeBytes(_devModeBytes, _caps);
            var cfg = CollectConfigFromUi(syncDevMode: false);
            cfg.Paper = parsed.CanonicalPaper;
            cfg.PaperCode = parsed.PaperCode;
            cfg.TrayCode = parsed.TrayCode;
            cfg.MediaType = parsed.MediaType;
            cfg.ResolutionDpi = parsed.ResolutionDpi;
            cfg.Color = parsed.Color;
            cfg.Duplex = parsed.Duplex;
            cfg.Copies = parsed.Copies;
            cfg.Collate = parsed.Collate;
            cfg.Staple = WinDriverService.ReadStapleFromDevMode(_printerName, _devModeBytes);
            if (parsed.Orientation is "portrait" or "landscape")
                cfg.Orientation = parsed.Orientation;
            ApplyConfigToUi(cfg);
        }
    }

    private void CbPresets_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_isInitializing) return;
        if (CbPresets.SelectedItem is not Preset p || p.Id <= 0) return;

        TxtPresetName.Text = p.Name;
        if (!string.IsNullOrEmpty(p.DevmodeB64) && (string.IsNullOrEmpty(p.PrinterName) || p.PrinterName == _printerName))
            _devModeBytes = WinDriverService.DeserializeDevMode(p.DevmodeB64) ?? _caps.DefaultDevModeBytes;
        else
            _devModeBytes = _caps.DefaultDevModeBytes ?? _winDriver.GetDefaultDevModeBytes(_printerName);

        ApplyConfigToUi(new PrintConfigModel
        {
            PrinterName = _printerName,
            OriginalPaper = p.OriginalPaper,
            Paper = p.Paper,
            PaperCode = p.PaperCode,
            FitToPaper = p.FitToPaper == 1,
            ScaleMode = p.ScaleMode,
            ScalePercent = p.ScalePercent,
            Color = p.Color,
            Duplex = p.Duplex,
            Copies = p.Copies,
            Collate = p.CollateCopies == 1,
            LayoutMode = p.LayoutMode,
            Staple = p.Staple,
            CoverMode = p.CoverMode,
            CoverTrayCode = p.CoverTrayCode,
            CoverDuplex = p.CoverDuplex,
            Tray = p.Tray,
            TrayCode = p.TrayCode,
            MediaType = p.MediaType,
            ResolutionDpi = p.ResolutionDpi,
            Orientation = p.Orientation,
            PrintEngine = GetSelectedTag(CbPrintEngine, "gdi"),
            DevModeBytes = _devModeBytes,
            DevModeB64 = WinDriverService.SerializeDevMode(_devModeBytes)
        });
    }

    private void BtnSavePreset_Click(object sender, RoutedEventArgs e)
    {
        string name = TxtPresetName.Text.Trim();
        if (string.IsNullOrEmpty(name))
        {
            MessageBox.Show("Vui lòng nhập tên mẫu cấu hình mới.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        var cfg = CollectConfigFromUi();
        _repo.CreatePreset(new Preset
        {
            Name = name,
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
        LoadPresetsToCombo();
        PresetsChanged?.Invoke();
        MessageBox.Show($"Đã lưu mẫu '{name}'.", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void BtnUpdatePreset_Click(object sender, RoutedEventArgs e)
    {
        if (CbPresets.SelectedItem is not Preset p || p.Id <= 0)
        {
            MessageBox.Show("Vui lòng chọn mẫu cần cập nhật.", "Thông báo", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        var cfg = CollectConfigFromUi();
        p.Name = string.IsNullOrWhiteSpace(TxtPresetName.Text) ? p.Name : TxtPresetName.Text.Trim();
        p.PrinterName = cfg.PrinterName;
        p.OriginalPaper = cfg.OriginalPaper;
        p.Paper = cfg.Paper;
        p.PaperCode = cfg.PaperCode;
        p.FitToPaper = cfg.FitToPaper ? 1 : 0;
        p.Duplex = cfg.Duplex;
        p.Color = cfg.Color;
        p.LayoutMode = cfg.LayoutMode;
        p.Staple = cfg.Staple;
        p.CoverMode = cfg.CoverMode;
        p.CoverTrayCode = cfg.CoverTrayCode;
        p.CoverDuplex = cfg.CoverDuplex;
        p.Tray = cfg.Tray;
        p.TrayCode = cfg.TrayCode;
        p.MediaType = cfg.MediaType;
        p.ResolutionDpi = cfg.ResolutionDpi;
        p.CollateCopies = cfg.Collate ? 1 : 0;
        p.ScaleMode = cfg.ScaleMode;
        p.ScalePercent = cfg.ScalePercent;
        p.Copies = cfg.Copies;
        p.Orientation = cfg.Orientation;
        p.DevmodeB64 = cfg.DevModeB64;
        p.DriverSummary = cfg.DriverSummary;
        _repo.UpdatePreset(p);
        LoadPresetsToCombo();
        PresetsChanged?.Invoke();
        MessageBox.Show($"Đã cập nhật mẫu '{p.Name}'.", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void BtnDeletePreset_Click(object sender, RoutedEventArgs e)
    {
        if (CbPresets.SelectedItem is not Preset p || p.Id <= 0)
        {
            MessageBox.Show("Vui lòng chọn mẫu cần xóa trong danh sách.", "Chưa chọn mẫu", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        if (MessageBox.Show($"Xóa mẫu '{p.Name}'?", "Xác nhận", MessageBoxButton.YesNo, MessageBoxImage.Question) == MessageBoxResult.Yes)
        {
            _repo.DeletePreset(p.Id);
            TxtPresetName.Text = string.Empty;
            LoadPresetsToCombo();
            PresetsChanged?.Invoke();
            MessageBox.Show($"Đã xóa mẫu '{p.Name}'.", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
        }
    }

    private void BtnApply_Click(object sender, RoutedEventArgs e)
    {
        ResultConfig = CollectConfigFromUi();
        DialogResult = true;
        Close();
    }

    private void BtnCancel_Click(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }

    private void CbScaleMode_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (TxtScalePercent != null)
            TxtScalePercent.IsEnabled = GetSelectedTag(CbScaleMode, "fit") == "custom";
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void CbLayoutMode_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (!_isInitializing && GetSelectedTag(CbLayoutMode, "standard") == "booklet")
            SelectComboByTag(CbDuplex, "2");
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void CbCoverMode_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        UpdateCoverControlsEnabled();
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void UpdateCoverControlsEnabled()
    {
        bool enabled = GetSelectedTag(CbCoverMode, "0") != "0";
        if (CbCoverTray != null) CbCoverTray.IsEnabled = enabled;
        if (CbCoverDuplex != null) CbCoverDuplex.IsEnabled = enabled;
    }

    private void AnyControl_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void AnyText_Changed(object sender, TextChangedEventArgs e)
    {
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void AnyCheck_Changed(object sender, RoutedEventArgs e)
    {
        if (!_isInitializing) UpdateSummaryLabel();
    }

    private void UpdateSummaryLabel()
    {
        if (TxtSummary == null) return;
        var cfg = CollectConfigFromUi(syncDevMode: false);
        string dup = cfg.Duplex == 1 ? "2 mặt dài" : (cfg.Duplex == 2 ? "2 mặt ngắn" : "1 mặt");
        string col = cfg.Color == 1 ? "In màu" : "Đen trắng";
        string lay = cfg.LayoutMode == "booklet" ? "Booklet" : (cfg.LayoutMode == "2up" ? "2-Up" : "Chuẩn");
        string eng = cfg.PrintEngine == "gdi" ? "GDI Driver" : "SumatraPDF";
        string cov = cfg.CoverMode switch
        {
            1 => "Bìa trước",
            4 => "Bìa sau",
            2 => "Bìa trước & sau",
            3 => "Toàn bộ khay bìa",
            _ => "Không bìa"
        };
        TxtSummary.Text = $"Tóm tắt: {cfg.Paper} | {dup} | {col} | {lay} | {cov} | {cfg.Copies} bản | {eng}";
    }

    private void SelectPaper(int paperCode, string paperName)
    {
        for (int i = 0; i < CbPaper.Items.Count; i++)
        {
            if (CbPaper.Items[i] is DriverPaperInfo p && paperCode > 0 && p.Code == paperCode)
            {
                CbPaper.SelectedIndex = i;
                return;
            }
        }
        string norm = TextHelper.NormalizePaperName(paperName).ToUpperInvariant();
        for (int i = 0; i < CbPaper.Items.Count; i++)
        {
            if (CbPaper.Items[i] is DriverPaperInfo p && p.Canonical.Equals(norm, StringComparison.OrdinalIgnoreCase))
            {
                CbPaper.SelectedIndex = i;
                return;
            }
        }
        if (CbPaper.Items.Count > 0) CbPaper.SelectedIndex = 0;
    }

    private static void SelectTray(ComboBox cb, int trayCode, string trayKey)
    {
        for (int i = 0; i < cb.Items.Count; i++)
        {
            if (cb.Items[i] is DriverBinInfo b && trayCode > 0 && b.Code == trayCode)
            {
                cb.SelectedIndex = i;
                return;
            }
        }
        if (!string.IsNullOrWhiteSpace(trayKey) && trayKey != "auto")
        {
            string clean = trayKey.Replace(" ", "").Replace("_", "").ToLowerInvariant();
            for (int i = 0; i < cb.Items.Count; i++)
            {
                if (cb.Items[i] is DriverBinInfo b)
                {
                    string bClean = b.Name.Replace(" ", "").Replace("_", "").ToLowerInvariant();
                    if (bClean == clean || bClean.Contains(clean))
                    {
                        cb.SelectedIndex = i;
                        return;
                    }
                }
            }
        }
        if (cb.Items.Count > 0) cb.SelectedIndex = 0;
    }

    private void SelectMediaType(int code)
    {
        for (int i = 0; i < CbMediaType.Items.Count; i++)
        {
            if (CbMediaType.Items[i] is DriverMediaTypeInfo m && m.Code == code)
            {
                CbMediaType.SelectedIndex = i;
                return;
            }
        }
        if (CbMediaType.Items.Count > 0) CbMediaType.SelectedIndex = 0;
    }

    private void SelectDpi(int dpi)
    {
        for (int i = 0; i < CbDpi.Items.Count; i++)
        {
            if (CbDpi.Items[i] is DriverResolutionInfo r && r.XDpi == dpi)
            {
                CbDpi.SelectedIndex = i;
                return;
            }
        }
        if (CbDpi.Items.Count > 0) CbDpi.SelectedIndex = 0;
    }

    private static void SelectComboByTag(ComboBox cb, string tag)
    {
        for (int i = 0; i < cb.Items.Count; i++)
        {
            if (cb.Items[i] is ComboBoxItem item && string.Equals(item.Tag?.ToString(), tag, StringComparison.OrdinalIgnoreCase))
            {
                cb.SelectedIndex = i;
                return;
            }
        }
        if (cb.Items.Count > 0) cb.SelectedIndex = 0;
    }

    private static string GetSelectedTag(ComboBox cb, string fallback)
        => (cb.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? fallback;
}
