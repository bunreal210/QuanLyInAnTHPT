using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.Helpers;

namespace QuanLyInAn.Wpf.Windows;

public partial class PrinterTestWindow : Window
{
    private readonly Repository _repo;
    private readonly Win32PrintService _printService;
    private readonly WinDriverService _winDriver;
    private readonly string _testPdfPath;
    private PrinterCapabilities _currentCaps = new();
    private byte[]? _currentDevModeBytes;

    public PrinterTestWindow(Repository repo, Win32PrintService printService, WinDriverService winDriver)
    {
        InitializeComponent();
        WindowsPlatformHelper.FitWindowToWorkArea(this, 920, 700);
        WindowsPlatformHelper.ApplyNativeChrome(this);
        _repo = repo;
        _printService = printService;
        _winDriver = winDriver;
        _testPdfPath = Path.Combine(DatabaseService.GetAppDataDir(), "tools", "sample_test.pdf");
        EnsureSamplePdf();
        LoadPrinters(forceRefresh: false);
    }

    private void Log(string message)
    {
        TxtLog.AppendText($"[{DateTime.Now:HH:mm:ss}] {message}{Environment.NewLine}");
        TxtLog.ScrollToEnd();
    }

    private void EnsureSamplePdf()
    {
        if (!File.Exists(_testPdfPath))
        {
            try
            {
                Win32PrintService.CreateSampleTestPdf(_testPdfPath, "KIỂM TRA DRIVER & CẤU HÌNH IN");
                Log($"[HỆ THỐNG] Đã tạo file PDF in thử tại: {_testPdfPath}");
            }
            catch (Exception ex)
            {
                Log($"[LỖI] Không thể tạo file PDF in thử: {ex.Message}");
            }
        }
    }

    private void LoadPrinters(bool forceRefresh)
    {
        var printers = _winDriver.ListWindowsPrinters(forceRefresh);
        CbPrinters.ItemsSource = printers;
        if (printers.Count == 0)
        {
            Log("[CẢNH BÁO] Không tìm thấy máy in nào trên Windows!");
            return;
        }
        Log($"[HỆ THỐNG] Tìm thấy {printers.Count} máy in trên Windows.");
        int idx = printers.FindIndex(p => p.IsDefault);
        CbPrinters.SelectedIndex = idx >= 0 ? idx : 0;
    }

    private void BtnRefresh_Click(object sender, RoutedEventArgs e) => LoadPrinters(forceRefresh: true);

    private void CbPrinters_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (CbPrinters.SelectedItem is not WindowsPrinterInfo p) return;
        TxtDisplayName.Text = p.WindowsName;
        _currentCaps = _winDriver.GetPrinterCapabilities(p.WindowsName);
        _currentDevModeBytes = _currentCaps.DefaultDevModeBytes;

        var bins = _currentCaps.Bins.Select(b => b.Name).ToList();
        int dmLen = _currentDevModeBytes?.Length ?? 0;

        TxtDriverInfo.Text =
            $"Driver: {_currentCaps.DriverName} | Cổng: {_currentCaps.PortName} | Trạng thái: {_currentCaps.StatusText} | DEVMODE: {dmLen} bytes\n" +
            $"Khay giấy ({bins.Count}): {(bins.Count > 0 ? string.Join(", ", bins) : "Không có")} | Media types: {_currentCaps.MediaTypes.Count} | Dập ghim: {(_currentCaps.StapleSupported ? "Có" : "Không")}";

        ChkDuplex.IsChecked = _currentCaps.DuplexSupported;
        ChkColor.IsChecked = _currentCaps.ColorSupported;
        ChkA3.IsChecked = _currentCaps.Papers.Any(x => x.Canonical.Equals("A3", StringComparison.OrdinalIgnoreCase));

        Log($"Đã chọn máy in: {p.WindowsName} (Driver: {_currentCaps.DriverName}, MaxCopies: {_currentCaps.MaxCopies})");
    }

    private void BtnSavePrinter_Click(object sender, RoutedEventArgs e)
    {
        if (CbPrinters.SelectedItem is not WindowsPrinterInfo p) return;
        var papers = _currentCaps.Papers.Select(x => x.Canonical).Distinct().ToList();
        _repo.SaveOrUpdatePrinter(new PrinterRecord
        {
            WindowsName = p.WindowsName,
            DisplayName = string.IsNullOrWhiteSpace(TxtDisplayName.Text) ? p.WindowsName : TxtDisplayName.Text.Trim(),
            DriverName = _currentCaps.DriverName,
            PortName = _currentCaps.PortName,
            ColorSupported = ChkColor.IsChecked == true ? 1 : 0,
            DuplexSupported = ChkDuplex.IsChecked == true ? 1 : 0,
            Papers = papers.Count > 0 ? string.Join(",", papers) : (ChkA3.IsChecked == true ? "A4,A3" : "A4"),
            DefaultDevmodeB64 = WinDriverService.SerializeDevMode(_currentDevModeBytes),
            Active = 1
        });
        MessageBox.Show($"Đã lưu cấu hình máy in '{p.WindowsName}' vào CSDL.", "Thành công", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void BtnDriverPrefs_Click(object sender, RoutedEventArgs e)
    {
        if (CbPrinters.SelectedItem is not WindowsPrinterInfo p) return;
        nint hwnd = new WindowInteropHelper(this).Handle;
        var res = _winDriver.OpenDriverPreferencesModal(p.WindowsName, hwnd, _currentDevModeBytes);
        if (res != null)
        {
            _currentDevModeBytes = res.DevModeBytes;
            Log($"[DRIVER] Đã cập nhật Preferences: {res.Summary}");
        }
    }

    private void BtnPreviewSample_Click(object sender, RoutedEventArgs e)
    {
        EnsureSamplePdf();
        if (File.Exists(_testPdfPath))
            Process.Start(new ProcessStartInfo(_testPdfPath) { UseShellExecute = true });
    }

    private async void BtnSendTestPrint_Click(object sender, RoutedEventArgs e)
    {
        if (CbPrinters.SelectedItem is not WindowsPrinterInfo p) return;
        var btn = sender as Button;
        if (btn != null && !btn.IsEnabled) return;
        if (btn != null) btn.IsEnabled = false;

        try
        {
            EnsureSamplePdf();

            string paper = (CbTestPaper.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "A4";
            int duplex = int.TryParse((CbTestDuplex.SelectedItem as ComboBoxItem)?.Tag?.ToString(), out int d) ? d : 1;
            int color = int.TryParse((CbTestColor.SelectedItem as ComboBoxItem)?.Tag?.ToString(), out int c) ? c : 0;
            int copies = int.TryParse(TxtCopies.Text.Trim(), out int cp) ? Math.Clamp(cp, 1, 5) : 1;
            string engine = (CbEngine.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? "gdi";

            Log($"Đang gửi lệnh in thử ({engine.ToUpperInvariant()}) tới [{p.WindowsName}]...");
            var res = await Task.Run(() => _printService.PrintPdfDocument(
                printerName: p.WindowsName,
                pdfPath: _testPdfPath,
                engine: engine,
                devModeBytes: _currentDevModeBytes,
                paper: paper,
                duplex: duplex,
                color: color,
                copies: copies,
                collate: true,
                docTitle: "QuanLyInAn Test Page"));

            if (res.Success)
                Log($"✅ THÀNH CÔNG: {res.Message}");
            else
                Log($"❌ LỖI: {res.Error}");
        }
        catch (Exception ex)
        {
            Log($"❌ LỖI NGOẠI LỆ: {ex.Message}");
        }
        finally
        {
            if (btn != null) btn.IsEnabled = true;
        }
    }

    private void BtnOpenWinDialog_Click(object sender, RoutedEventArgs e)
    {
        if (CbPrinters.SelectedItem is not WindowsPrinterInfo p) return;
        EnsureSamplePdf();

        string paper = (CbTestPaper.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "A4";
        int duplex = int.TryParse((CbTestDuplex.SelectedItem as ComboBoxItem)?.Tag?.ToString(), out int d) ? d : 1;
        int color = int.TryParse((CbTestColor.SelectedItem as ComboBoxItem)?.Tag?.ToString(), out int c) ? c : 0;
        int copies = int.TryParse(TxtCopies.Text.Trim(), out int cp) ? Math.Clamp(cp, 1, 5) : 1;

        nint hwnd = new WindowInteropHelper(this).Handle;
        var dlgRes = _winDriver.ShowNativeWindowsPrintDialog(hwnd, p.WindowsName, copies, duplex, color, paper, 2, _currentDevModeBytes);
        if (dlgRes == null)
        {
            Log("[HỦY] Người dùng đã đóng hộp thoại in Windows.");
            return;
        }

        _currentDevModeBytes = dlgRes.DevModeBytes;
        Log($"[CTRL+P] Đã chọn máy '{dlgRes.PrinterName}' | {dlgRes.DriverSummary} | {dlgRes.Copies} bản");
        var res = _printService.PrintPdfDocument(
            printerName: dlgRes.PrinterName,
            pdfPath: _testPdfPath,
            engine: "gdi",
            devModeBytes: dlgRes.DevModeBytes,
            paper: dlgRes.Paper,
            paperCode: dlgRes.PaperCode,
            duplex: dlgRes.Duplex,
            color: dlgRes.Color,
            copies: dlgRes.Copies,
            collate: dlgRes.Collate,
            staple: dlgRes.Staple,
            trayCode: dlgRes.TrayCode,
            mediaType: dlgRes.MediaType,
            resolutionDpi: dlgRes.ResolutionDpi,
            docTitle: "QuanLyInAn Native Dialog Test");

        Log(res.Success ? $"✅ THÀNH CÔNG: {res.Message}" : $"❌ LỖI: {res.Error}");
    }
}
