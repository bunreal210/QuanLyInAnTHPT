using Microsoft.Data.Sqlite;
using QuanLyInAn.Core.Data;

namespace QuanLyInAn.Core.Services;

public sealed class BackupService
{
    private readonly DatabaseService _db;

    public BackupService(DatabaseService db)
    {
        _db = db;
    }

    public (bool Success, string PathOrError) CreateDatabaseBackup(string? destinationDir = null)
    {
        string dbPath = _db.DatabasePath;
        if (!File.Exists(dbPath))
            return (false, $"File CSDL không tồn tại tại: {dbPath}");

        destinationDir ??= Path.Combine(Path.GetDirectoryName(dbPath) ?? DatabaseService.GetAppDataDir(), "backups");
        try
        {
            Directory.CreateDirectory(destinationDir);
            string backupPath = Path.Combine(destinationDir, $"PrintManager_Backup_{DateTime.Now:yyyyMMdd_HHmmss}.bak");

            using var source = _db.CreateConnection();
            using var dest = new SqliteConnection($"Data Source={backupPath}");
            dest.Open();
            source.BackupDatabase(dest);
            return (true, backupPath);
        }
        catch (Exception ex)
        {
            return (false, ex.Message);
        }
    }

    public (bool Success, string Message) RestoreDatabaseFromBackup(string backupPath)
    {
        if (!File.Exists(backupPath))
            return (false, $"File sao lưu không tồn tại: {backupPath}");

        try
        {
            using (var testConn = new SqliteConnection($"Data Source={backupPath};Mode=ReadOnly"))
            {
                testConn.Open();
                using var cmd = testConn.CreateCommand();
                cmd.CommandText = "PRAGMA integrity_check;";
                string? result = cmd.ExecuteScalar()?.ToString();
                if (!string.Equals(result, "ok", StringComparison.OrdinalIgnoreCase))
                    return (false, "File sao lưu bị lỗi hoặc không phải file SQLite hợp lệ!");
            }

            string dbPath = _db.DatabasePath;
            SqliteConnection.ClearAllPools();
            if (File.Exists(dbPath))
                File.Copy(dbPath, dbPath + ".pre_restore", overwrite: true);

            using (var source = new SqliteConnection($"Data Source={backupPath};Mode=ReadOnly"))
            using (var dest = _db.CreateConnection())
            {
                source.Open();
                source.BackupDatabase(dest);
            }
            SqliteConnection.ClearAllPools();

            _db.Initialize();
            return (true, $"Đã khôi phục thành công CSDL từ: {Path.GetFileName(backupPath)}");
        }
        catch (Exception ex)
        {
            return (false, $"Lỗi khôi phục CSDL: {ex.Message}");
        }
    }
}
