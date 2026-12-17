using System.Windows;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Services;
using QuanLyInAn.Wpf.ViewModels;

namespace QuanLyInAn.Wpf;

public partial class App : Application
{
    private DeltaSyncService? _deltaSync;
    private OfficeComPool? _officePool;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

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

    protected override void OnExit(ExitEventArgs e)
    {
        _deltaSync?.Dispose();
        _officePool?.Dispose();
        base.OnExit(e);
    }
}
