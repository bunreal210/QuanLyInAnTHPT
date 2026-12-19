using System.IO;
using System.Windows;
using System.Windows.Threading;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.Helpers;
using QuanLyInAn.Wpf.ViewModels;

namespace QuanLyInAn.Wpf;

public partial class App : Application
{
    private const string SingleInstanceMutexName = @"Local\QuanLyInAnTHPT_Wpf_SingleInstance";
    private Mutex? _singleInstanceMutex;
    private bool _ownsMutex;
    private DeltaSyncService? _deltaSync;
    private OfficeComPool? _officePool;

    protected override void OnStartup(StartupEventArgs e)
    {
        RegisterExceptionHandlers();

        _singleInstanceMutex = new Mutex(true, SingleInstanceMutexName, out bool createdNew);
        _ownsMutex = createdNew;
        if (!createdNew)
        {
            WindowsPlatformHelper.TryFocusExistingInstance("Phần mềm Quản lý In ấn");
            Shutdown(0);
            return;
        }

        base.OnStartup(e);

        try
        {
            var db = new DatabaseService();
            db.Initialize();

            var repo = new Repository(db);
            var pricing = new PricingService(repo);
            var storage = new StorageService(repo);
            var pdf = new PdfProcessingService();
            var winDriver = new WinDriverService(pdf);
            var inspector = new FastDocumentInspector(pdf);
            _officePool = new OfficeComPool();
            var converter = new DocumentConverterService(repo, pdf, _officePool);
            var printer = new Win32PrintService(repo, pdf, winDriver, _officePool);
            var receipt = new ReceiptService();
            var excel = new ExcelSyncService(db, repo, storage);
            var reports = new ReportService(db);
            var backup = new BackupService(db);
            _deltaSync = new DeltaSyncService(db, repo);

            Task.Run(() => DocumentConverterService.CleanOldTempFiles(12));

            var vm = new MainViewModel(
                db, repo, pricing, storage, pdf, winDriver, inspector, converter,
                printer, receipt, excel, reports, backup, _deltaSync);

            var window = new MainWindow(vm);
            MainWindow = window;
            window.Show();

            // Start Delta Sync watcher and initial sync in background
            Task.Run(() =>
            {
                _deltaSync.SyncNow();
                _deltaSync.StartWatching();
            });
        }
        catch (Exception ex)
        {
            LogCrash("StartupError", ex);
            MessageBox.Show(
                $"Không thể khởi động ứng dụng:\n{ex.Message}\n\nChi tiết đã được lưu tại app_crash.log.",
                "Lỗi khởi động - Quản Lý In Ấn THPT",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            Shutdown(1);
        }
    }

    private void RegisterExceptionHandlers()
    {
        DispatcherUnhandledException += OnDispatcherUnhandledException;
        AppDomain.CurrentDomain.UnhandledException += OnCurrentDomainUnhandledException;
        TaskScheduler.UnobservedTaskException += OnUnobservedTaskException;
    }

    private void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        LogCrash("DispatcherUnhandledException", e.Exception);
        MessageBox.Show(
            $"Đã xảy ra lỗi không mong muốn:\n{e.Exception.Message}\n\nỨng dụng vẫn tiếp tục chạy. Chi tiết lỗi đã được ghi vào app_crash.log.",
            "Cảnh báo lỗi - Quản Lý In Ấn THPT",
            MessageBoxButton.OK,
            MessageBoxImage.Warning);
        e.Handled = true;
    }

    private static void OnCurrentDomainUnhandledException(object sender, UnhandledExceptionEventArgs e)
    {
        if (e.ExceptionObject is Exception ex)
            LogCrash("AppDomainUnhandledException", ex);
    }

    private static void OnUnobservedTaskException(object? sender, UnobservedTaskExceptionEventArgs e)
    {
        LogCrash("UnobservedTaskException", e.Exception);
        e.SetObserved();
    }

    private static void LogCrash(string source, Exception ex)
    {
        try
        {
            string logDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "QuanLyInAn");
            Directory.CreateDirectory(logDir);
            string logPath = Path.Combine(logDir, "app_crash.log");
            string entry =
                $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [{source}] [{WindowsPlatformHelper.OsDescription}]{Environment.NewLine}" +
                $"{ex}{Environment.NewLine}{new string('-', 72)}{Environment.NewLine}";
            File.AppendAllText(logPath, entry);
        }
        catch
        {
            // Never throw while logging a crash
        }
    }

    protected override void OnExit(ExitEventArgs e)
    {
        _deltaSync?.Dispose();
        _officePool?.Dispose();

        if (_singleInstanceMutex != null)
        {
            if (_ownsMutex)
            {
                try { _singleInstanceMutex.ReleaseMutex(); } catch { }
            }
            _singleInstanceMutex.Dispose();
            _singleInstanceMutex = null;
        }

        base.OnExit(e);
    }
}
