using System.Windows;
using Microsoft.Win32;
using QuanLyInAn.Wpf.ViewModels;

namespace QuanLyInAn.Wpf;

public partial class MainWindow : Window
{
    private readonly MainViewModel _vm;

    public MainWindow(MainViewModel vm)
    {
        InitializeComponent();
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
            {
                await _vm.AddFilesToQueueAsync(files);
            }
        }
    }

    private async void BtnAddFiles_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Title = "Chọn tài liệu cần in",
            Filter = "Tài liệu hỗ trợ|*.pdf;*.doc;*.docx;*.xls;*.xlsx;*.ppt;*.pptx;*.jpg;*.jpeg;*.png;*.bmp|Tất cả tài liệu|*.*"
        };

        if (dlg.ShowDialog() == true)
        {
            await _vm.AddFilesToQueueAsync(dlg.FileNames);
        }
    }

    private void BtnPickCloudFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog
        {
            Title = "Chọn thư mục Google Drive hoặc OneDrive dùng chung"
        };
        if (dlg.ShowDialog() == true)
        {
            _vm.CloudSyncFolder = dlg.FolderName;
            _vm.SaveCloudSyncSettingsCommand.Execute(null);
        }
    }

    private void BtnPickStorageFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog
        {
            Title = "Chọn thư mục lưu bản sao tài liệu đã in"
        };
        if (dlg.ShowDialog() == true)
        {
            _vm.StorageDirSetting = dlg.FolderName;
        }
    }

    private void BtnPickExcelFile_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog
        {
            Title = "Chọn nơi lưu file Excel tổng hợp",
            FileName = "TongHopInAn.xlsx",
            Filter = "Excel Workbook|*.xlsx"
        };
        if (dlg.ShowDialog() == true)
        {
            _vm.ExcelPathSetting = dlg.FileName;
        }
    }

    private void BtnRestoreBackup_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Chọn bản sao lưu dữ liệu",
            Filter = "Bản sao lưu|*.bak|Tất cả|*.*"
        };
        if (dlg.ShowDialog() == true)
        {
            var confirm = MessageBox.Show(
                "Khôi phục sẽ thay thế dữ liệu hiện tại bằng bản sao lưu đã chọn. Bạn có chắc muốn tiếp tục?",
                "Xác nhận khôi phục",
                MessageBoxButton.YesNo,
                MessageBoxImage.Warning);
            if (confirm == MessageBoxResult.Yes)
            {
                _vm.RestoreDatabase(dlg.FileName);
            }
        }
    }

    private void BtnImportTeachers_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls", Title = "Chọn file Excel danh sách Giáo viên" };
        if (dlg.ShowDialog() == true)
            _vm.ImportRequestersExcel(dlg.FileName, "teacher");
    }

    private void BtnImportClasses_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls", Title = "Chọn file Excel danh sách Lớp" };
        if (dlg.ShowDialog() == true)
            _vm.ImportRequestersExcel(dlg.FileName, "class");
    }

    private void BtnExportSampleTeacher_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new SaveFileDialog
        {
            FileName = "Mau_Danh_Sach_GiaoVien.xlsx",
            Filter = "Excel Workbook|*.xlsx"
        };
        if (dlg.ShowDialog() == true)
            _vm.ExportSampleExcel(dlg.FileName, "teacher");
    }
}
