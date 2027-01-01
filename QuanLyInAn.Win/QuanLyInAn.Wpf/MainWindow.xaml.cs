using System.Windows;
using System.Windows.Interop;
using Microsoft.Win32;
using QuanLyInAn.Wpf.Helpers;
using QuanLyInAn.Wpf.ViewModels;

namespace QuanLyInAn.Wpf;

public partial class MainWindow : Window
{
    private readonly MainViewModel _vm;

    public MainWindow(MainViewModel vm)
    {
        InitializeComponent();
        WindowsPlatformHelper.FitWindowToWorkArea(this, 1380, 830, autoMaximizeOnCompactScreen: true);
        WindowsPlatformHelper.ApplyNativeChrome(this);
        _vm = vm;
        DataContext = _vm;
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            e.Effects = DragDropEffects.Copy;
            e.Handled = true;
        }
    }

    private async void Window_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            if (e.Data.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0)
                await _vm.AddFilesToQueueAsync(files);
        }
    }

    private async void BtnAddFiles_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Title = "Chọn tài liệu để in",
            Filter = "Tài liệu hỗ trợ|*.pdf;*.doc;*.docx;*.rtf;*.xls;*.xlsx;*.ppt;*.pptx;*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff|Tất cả file|*.*"
        };
        if (dlg.ShowDialog() == true)
            await _vm.AddFilesToQueueAsync(dlg.FileNames);
    }

    private void BtnOpenPrintConfig_Click(object sender, RoutedEventArgs e) => _vm.OpenPrintConfigDialog(this);

    private void BtnSaveCurrentPreset_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new Window
        {
            Title = "Lưu mẫu cấu hình",
            Width = 420,
            Height = 190,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Owner = this,
            ResizeMode = ResizeMode.NoResize,
            Background = System.Windows.Media.Brushes.White
        };
        var panel = new System.Windows.Controls.StackPanel { Margin = new Thickness(18) };
        panel.Children.Add(new System.Windows.Controls.TextBlock
        {
            Text = "Lưu mẫu cấu hình in hiện tại",
            FontSize = 14,
            FontWeight = FontWeights.Bold,
            Margin = new Thickness(0, 0, 0, 6)
        });
        panel.Children.Add(new System.Windows.Controls.TextBlock
        {
            Text = "Nhập tên dễ nhớ (gồm cả thiết lập Driver Windows):",
            FontSize = 12,
            Margin = new Thickness(0, 0, 0, 8)
        });
        var txt = new System.Windows.Controls.TextBox { Margin = new Thickness(0, 0, 0, 14) };
        panel.Children.Add(txt);

        var btnRow = new System.Windows.Controls.StackPanel
        {
            Orientation = System.Windows.Controls.Orientation.Horizontal,
            HorizontalAlignment = HorizontalAlignment.Right
        };
        var btnCancel = new System.Windows.Controls.Button
        {
            Content = "Hủy",
            IsCancel = true,
            Style = TryFindResource("SecondaryButtonStyle") as Style,
            Margin = new Thickness(0, 0, 8, 0),
            Padding = new Thickness(14, 6, 14, 6)
        };
        var btnSave = new System.Windows.Controls.Button
        {
            Content = "💾 Lưu mẫu",
            IsDefault = true,
            Style = TryFindResource("PrimaryButtonStyle") as Style,
            Padding = new Thickness(16, 6, 16, 6)
        };
        btnSave.Click += (_, _) =>
        {
            if (!string.IsNullOrWhiteSpace(txt.Text))
            {
                _vm.SaveCurrentAsPreset(txt.Text);
                dialog.Close();
            }
        };
        btnRow.Children.Add(btnCancel);
        btnRow.Children.Add(btnSave);
        panel.Children.Add(btnRow);
        dialog.Content = panel;
        txt.Focus();
        dialog.ShowDialog();
    }

    private void BtnNativeDriverPrefs_Click(object sender, RoutedEventArgs e)
    {
        nint hwnd = new WindowInteropHelper(this).Handle;
        _vm.OpenNativeDriverPreferences(hwnd);
    }

    private async void BtnPrintWindowsNative_Click(object sender, RoutedEventArgs e)
    {
        nint hwnd = new WindowInteropHelper(this).Handle;
        await _vm.ExecuteWindowsNativePrintAsync(hwnd);
    }

    private void BtnFullscreenPreview_Click(object sender, RoutedEventArgs e) => _vm.OpenFullscreenPreview(this);

    private async void BtnReprintHistory_Click(object sender, RoutedEventArgs e)
    {
        await _vm.ReprintHistoryJobAsync(() => MainTabs.SelectedIndex = 0);
    }

    private void BtnOpenPrinterTest_Click(object sender, RoutedEventArgs e) => _vm.OpenPrinterTestWindow(this);

    private void BtnPickCloudFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Chọn thư mục Google Drive hoặc OneDrive dùng chung" };
        if (dlg.ShowDialog() == true)
        {
            _vm.CloudSyncFolder = dlg.FolderName;
            _vm.SaveCloudSyncSettingsCommand.Execute(null);
        }
    }

    private void BtnPickStorageFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Chọn thư mục lưu bản sao đề in (DeDaIn)" };
        if (dlg.ShowDialog() == true)
            _vm.StorageDirSetting = dlg.FolderName;
    }

    private void BtnPickExcelFile_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog { Title = "Chọn file Excel tổng hợp", FileName = "TongHopInAn.xlsx", Filter = "Excel Workbook|*.xlsx" };
        if (dlg.ShowDialog() == true)
            _vm.ExcelPathSetting = dlg.FileName;
    }

    private void BtnRestoreBackup_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Title = "Chọn file sao lưu CSDL (.bak)", Filter = "SQLite Backup|*.bak|All files|*.*" };
        if (dlg.ShowDialog() == true)
        {
            if (MessageBox.Show("Khôi phục CSDL sẽ ghi đè dữ liệu hiện tại (có lưu bản dự phòng .pre_restore). Tiếp tục?",
                "Xác nhận khôi phục", MessageBoxButton.YesNo, MessageBoxImage.Warning) == MessageBoxResult.Yes)
            {
                _vm.RestoreDatabase(dlg.FileName);
            }
        }
    }

    private void BtnImportTeachers_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls", Title = "Chọn file Excel danh sách Giáo viên" };
        if (dlg.ShowDialog() == true) _vm.ImportRequestersExcel(dlg.FileName, "teacher");
    }

    private void BtnImportClasses_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls", Title = "Chọn file Excel danh sách Lớp" };
        if (dlg.ShowDialog() == true) _vm.ImportRequestersExcel(dlg.FileName, "class");
    }

    private void BtnExportSampleClass_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog { FileName = "Mau_Danh_Sach_Lop.xlsx", Filter = "Excel Workbook|*.xlsx" };
        if (dlg.ShowDialog() == true) _vm.ExportSampleExcel(dlg.FileName, "class");
    }

    private void BtnExportSampleTeacher_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog { FileName = "Mau_Danh_Sach_GiaoVien.xlsx", Filter = "Excel Workbook|*.xlsx" };
        if (dlg.ShowDialog() == true) _vm.ExportSampleExcel(dlg.FileName, "teacher");
    }
}
