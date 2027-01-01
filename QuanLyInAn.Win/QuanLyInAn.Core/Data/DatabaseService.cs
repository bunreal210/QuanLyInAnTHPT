using Microsoft.Data.Sqlite;
using QuanLyInAn.Core.Helpers;

namespace QuanLyInAn.Core.Data;

public sealed class DatabaseService
{
    private readonly string _dbPath;

    public DatabaseService(string? customDbPath = null)
    {
        _dbPath = customDbPath ?? ResolveDefaultDbPath();
        string? dir = Path.GetDirectoryName(_dbPath);
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);
    }

    public string DatabasePath => _dbPath;
    public static string MachineName => Environment.MachineName;

    public static string GetAppDataDir()
    {
        string baseDir = AppContext.BaseDirectory;
        string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        string programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);

        bool inProgramFiles =
            (!string.IsNullOrEmpty(programFiles) && baseDir.StartsWith(programFiles, StringComparison.OrdinalIgnoreCase)) ||
            (!string.IsNullOrEmpty(programFilesX86) && baseDir.StartsWith(programFilesX86, StringComparison.OrdinalIgnoreCase));

        if (!inProgramFiles && IsDirectoryWritable(Path.Combine(baseDir, "data")))
            return baseDir;

        string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        string appDir = Path.Combine(localAppData, "QuanLyInAn");
        Directory.CreateDirectory(appDir);
        return appDir;
    }

    private static bool IsDirectoryWritable(string path)
    {
        try
        {
            Directory.CreateDirectory(path);
            string testFile = Path.Combine(path, $".write_test_{Environment.ProcessId}");
            File.WriteAllText(testFile, "ok");
            File.Delete(testFile);
            return true;
        }
        catch
        {
            return false;
        }
    }

    public static string ResolveDefaultDbPath()
    {
        string appDir = GetAppDataDir();
        string configFile = Path.Combine(appDir, "local_config.txt");
        if (File.Exists(configFile))
        {
            try
            {
                string custom = File.ReadAllText(configFile).Trim();
                if (!string.IsNullOrEmpty(custom))
                {
                    string? parent = Path.GetDirectoryName(custom);
                    if (!string.IsNullOrEmpty(parent) && Directory.Exists(parent))
                        return custom;
                }
            }
            catch { }
        }

        // Check if running inside workspace alongside existing Python data/print_manager.db
        string? current = AppContext.BaseDirectory;
        for (int i = 0; i < 6 && !string.IsNullOrEmpty(current); i++)
        {
            string candidate = Path.Combine(current, "data", "print_manager.db");
            if (File.Exists(candidate))
                return candidate;
            current = Directory.GetParent(current)?.FullName;
        }

        string dataDir = Path.Combine(appDir, "data");
        Directory.CreateDirectory(dataDir);
        return Path.Combine(dataDir, "print_manager.db");
    }

    public SqliteConnection CreateConnection()
    {
        var builder = new SqliteConnectionStringBuilder
        {
            DataSource = _dbPath,
            Mode = SqliteOpenMode.ReadWriteCreate,
            Cache = SqliteCacheMode.Shared,
            Pooling = true
        };

        var conn = new SqliteConnection(builder.ToString());
        conn.Open();

        using var pragma = conn.CreateCommand();
        pragma.CommandText = """
            PRAGMA journal_mode = WAL;
            PRAGMA busy_timeout = 10000;
            PRAGMA foreign_keys = ON;
            PRAGMA synchronous = NORMAL;
            PRAGMA temp_store = MEMORY;
            PRAGMA cache_size = -16000;
            """;
        pragma.ExecuteNonQuery();
        return conn;
    }

    public void Initialize()
    {
        using var conn = CreateConnection();
        using var tx = conn.BeginTransaction();

        ExecuteNonQuery(conn, tx, BaseSchemaSql);

        // Backward-compatible migrations for existing Python DBs + Delta Sync columns
        EnsureColumn(conn, tx, "requesters", "student_count", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "requesters", "sync_uuid", "TEXT");
        EnsureColumn(conn, tx, "requesters", "updated_at", "TEXT");

        EnsureColumn(conn, tx, "printers", "driver_name", "TEXT");
        EnsureColumn(conn, tx, "printers", "port_name", "TEXT");
        EnsureColumn(conn, tx, "printers", "default_devmode_b64", "TEXT");

        EnsureColumn(conn, tx, "price_rules", "sync_uuid", "TEXT");
        EnsureColumn(conn, tx, "price_rules", "updated_at", "TEXT");

        EnsureColumn(conn, tx, "presets", "printer_name", "TEXT");
        EnsureColumn(conn, tx, "presets", "original_paper", "TEXT NOT NULL DEFAULT 'auto'");
        EnsureColumn(conn, tx, "presets", "paper_code", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "fit_to_paper", "INTEGER NOT NULL DEFAULT 1");
        EnsureColumn(conn, tx, "presets", "layout_mode", "TEXT NOT NULL DEFAULT 'standard'");
        EnsureColumn(conn, tx, "presets", "staple", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "cover_mode", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "cover_tray_code", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "cover_duplex", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "tray", "TEXT NOT NULL DEFAULT 'auto'");
        EnsureColumn(conn, tx, "presets", "tray_code", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "media_type", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "resolution_dpi", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "presets", "collate_copies", "INTEGER NOT NULL DEFAULT 1");
        EnsureColumn(conn, tx, "presets", "scale_mode", "TEXT NOT NULL DEFAULT 'fit'");
        EnsureColumn(conn, tx, "presets", "scale_percent", "INTEGER NOT NULL DEFAULT 100");
        EnsureColumn(conn, tx, "presets", "copies", "INTEGER NOT NULL DEFAULT 1");
        EnsureColumn(conn, tx, "presets", "devmode_b64", "TEXT");
        EnsureColumn(conn, tx, "presets", "driver_summary", "TEXT");
        EnsureColumn(conn, tx, "presets", "sync_uuid", "TEXT");
        EnsureColumn(conn, tx, "presets", "updated_at", "TEXT");

        EnsureColumn(conn, tx, "print_jobs", "original_paper", "TEXT DEFAULT 'auto'");
        EnsureColumn(conn, tx, "print_jobs", "layout_mode", "TEXT DEFAULT 'standard'");
        EnsureColumn(conn, tx, "print_jobs", "staple", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "cover_mode", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "cover_tray_code", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "cover_duplex", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "sheets_a3", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "sheets_a4_regular", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "sheets_a4_cover", "INTEGER NOT NULL DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "tray", "TEXT DEFAULT 'auto'");
        EnsureColumn(conn, tx, "print_jobs", "media_type", "TEXT");
        EnsureColumn(conn, tx, "print_jobs", "resolution_dpi", "INTEGER DEFAULT 0");
        EnsureColumn(conn, tx, "print_jobs", "orientation", "TEXT DEFAULT 'auto'");
        EnsureColumn(conn, tx, "print_jobs", "collate_copies", "INTEGER DEFAULT 1");
        EnsureColumn(conn, tx, "print_jobs", "scale_mode", "TEXT DEFAULT 'fit'");
        EnsureColumn(conn, tx, "print_jobs", "print_engine", "TEXT DEFAULT 'sumatra'");
        EnsureColumn(conn, tx, "print_jobs", "driver_summary", "TEXT");
        EnsureColumn(conn, tx, "print_jobs", "sync_uuid", "TEXT");
        EnsureColumn(conn, tx, "print_jobs", "updated_at", "TEXT");
        EnsureColumn(conn, tx, "print_jobs", "updated_by_machine", "TEXT");

        ExecuteNonQuery(conn, tx, """
            CREATE TABLE IF NOT EXISTS applied_sync_events (
                event_id TEXT PRIMARY KEY,
                source_machine TEXT NOT NULL,
                event_type TEXT NOT NULL,
                applied_at TEXT NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_print_jobs_sync_uuid ON print_jobs(sync_uuid);
            CREATE INDEX IF NOT EXISTS idx_requesters_sync_uuid ON requesters(sync_uuid);
            CREATE INDEX IF NOT EXISTS idx_price_rules_sync_uuid ON price_rules(sync_uuid);
            CREATE INDEX IF NOT EXISTS idx_print_jobs_dashboard ON print_jobs(status, paid_status, is_free);
            CREATE INDEX IF NOT EXISTS idx_print_jobs_created_status ON print_jobs(created_at, status);
            CREATE INDEX IF NOT EXISTS idx_requesters_type_active ON requesters(type, active);
            """);

        BackfillSyncUuids(conn, tx, "requesters");
        BackfillSyncUuids(conn, tx, "print_jobs");
        BackfillSyncUuids(conn, tx, "price_rules");
        BackfillSyncUuids(conn, tx, "presets");
        BackfillPaperBreakdowns(conn, tx);

        SeedDefaultData(conn, tx);

        tx.Commit();
    }

    private static void EnsureColumn(SqliteConnection conn, SqliteTransaction tx, string table, string column, string definition)
    {
        using var check = conn.CreateCommand();
        check.Transaction = tx;
        check.CommandText = $"PRAGMA table_info({table});";
        using var reader = check.ExecuteReader();
        while (reader.Read())
        {
            if (string.Equals(reader.GetString(1), column, StringComparison.OrdinalIgnoreCase))
                return;
        }
        reader.Close();

        ExecuteNonQuery(conn, tx, $"ALTER TABLE {table} ADD COLUMN {column} {definition};");
    }

    private static void BackfillSyncUuids(SqliteConnection conn, SqliteTransaction tx, string table)
    {
        var ids = new List<long>();
        using (var cmd = conn.CreateCommand())
        {
            cmd.Transaction = tx;
            cmd.CommandText = $"SELECT id FROM {table} WHERE sync_uuid IS NULL OR sync_uuid = '';";
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
                ids.Add(reader.GetInt64(0));
        }

        string nowUtc = DateTime.UtcNow.ToString("O");
        foreach (long id in ids)
        {
            using var upd = conn.CreateCommand();
            upd.Transaction = tx;
            upd.CommandText = $"UPDATE {table} SET sync_uuid = @uuid, updated_at = COALESCE(updated_at, @now) WHERE id = @id;";
            upd.Parameters.AddWithValue("@uuid", Guid.NewGuid().ToString("N"));
            upd.Parameters.AddWithValue("@now", nowUtc);
            upd.Parameters.AddWithValue("@id", id);
            upd.ExecuteNonQuery();
        }
    }

    private static void BackfillPaperBreakdowns(SqliteConnection conn, SqliteTransaction tx)
    {
        var pending = new List<(long Id, int A3, int A4Reg, int A4Cov)>();
        using (var cmd = conn.CreateCommand())
        {
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT id, sheets, paper, pages, copies, duplex, layout_mode, cover_mode, cover_duplex, media_type
                FROM print_jobs
                WHERE COALESCE(sheets, 0) > 0
                  AND COALESCE(sheets_a3, 0) = 0
                  AND COALESCE(sheets_a4_regular, 0) = 0
                  AND COALESCE(sheets_a4_cover, 0) = 0;
                """;
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                long id = reader.GetInt64(0);
                int sheets = reader.IsDBNull(1) ? 0 : reader.GetInt32(1);
                string paper = reader.IsDBNull(2) ? "A4" : reader.GetString(2);
                int pages = reader.IsDBNull(3) ? 1 : reader.GetInt32(3);
                int copies = reader.IsDBNull(4) ? 1 : reader.GetInt32(4);
                int duplex = reader.IsDBNull(5) ? 1 : reader.GetInt32(5);
                string layoutMode = reader.IsDBNull(6) ? "standard" : reader.GetString(6);
                int coverMode = reader.IsDBNull(7) ? 0 : reader.GetInt32(7);
                int coverDuplex = reader.IsDBNull(8) ? 0 : reader.GetInt32(8);
                string? mediaType = reader.IsDBNull(9) ? null : reader.GetString(9);

                var (a3, a4Reg, a4Cov) = PaperBreakdownHelper.ResolveJobPaperBreakdown(
                    0, 0, 0, sheets, paper, pages, copies, duplex, layoutMode, coverMode, coverDuplex, mediaType);
                if (a3 + a4Reg + a4Cov > 0)
                    pending.Add((id, a3, a4Reg, a4Cov));
            }
        }

        foreach (var item in pending)
        {
            using var upd = conn.CreateCommand();
            upd.Transaction = tx;
            upd.CommandText = "UPDATE print_jobs SET sheets_a3 = @a3, sheets_a4_regular = @a4Reg, sheets_a4_cover = @a4Cov WHERE id = @id;";
            upd.Parameters.AddWithValue("@a3", item.A3);
            upd.Parameters.AddWithValue("@a4Reg", item.A4Reg);
            upd.Parameters.AddWithValue("@a4Cov", item.A4Cov);
            upd.Parameters.AddWithValue("@id", item.Id);
            upd.ExecuteNonQuery();
        }
    }

    private void SeedDefaultData(SqliteConnection conn, SqliteTransaction tx)
    {
        // 1. Seed 42 classes if empty
        using (var check = conn.CreateCommand())
        {
            check.Transaction = tx;
            check.CommandText = "SELECT COUNT(*) FROM requesters WHERE type = 'class';";
            long count = (long)(check.ExecuteScalar() ?? 0L);
            if (count == 0)
            {
                string nowUtc = DateTime.UtcNow.ToString("O");
                foreach (int grade in new[] { 10, 11, 12 })
                {
                    for (int num = 1; num <= 14; num++)
                    {
                        string name = $"{grade}A{num}";
                        using var ins = conn.CreateCommand();
                        ins.Transaction = tx;
                        ins.CommandText = """
                            INSERT INTO requesters (sync_uuid, name, type, department, grade, student_count, note, updated_at)
                            VALUES (@uuid, @name, 'class', NULL, @grade, 45, @note, @now);
                            """;
                        ins.Parameters.AddWithValue("@uuid", $"class-{name}");
                        ins.Parameters.AddWithValue("@name", name);
                        ins.Parameters.AddWithValue("@grade", grade);
                        ins.Parameters.AddWithValue("@note", $"Lớp {name}");
                        ins.Parameters.AddWithValue("@now", nowUtc);
                        ins.ExecuteNonQuery();
                    }
                }
            }
        }

        // 2. Default settings
        string backupDir = Path.Combine(Path.GetDirectoryName(_dbPath) ?? GetAppDataDir(), "backups");
        var defaults = new Dictionary<string, string>
        {
            ["storage_dir"] = @"D:\DeDaIn",
            ["excel_path"] = @"D:\DeDaIn\TongHopInAn.xlsx",
            ["pricing_unit"] = "sheet",
            ["unaccent_folder_name"] = "0",
            ["save_converted_pdf"] = "1",
            ["warn_high_pages_threshold"] = "100",
            ["warn_high_copies_threshold"] = "100",
            ["sumatra_path"] = "",
            ["libreoffice_path"] = "",
            ["backup_dir"] = backupDir,
            ["auto_backup_days"] = "30",
            ["print_engine"] = "gdi",
            ["gdi_render_dpi"] = "300",
            ["school_name"] = "TRƯỜNG THPT BẮC ĐÔNG QUAN",
            ["cloud_sync_folder"] = "",
            ["cloud_auto_sync"] = "1"
        };

        foreach (var kv in defaults)
        {
            using var ins = conn.CreateCommand();
            ins.Transaction = tx;
            ins.CommandText = "INSERT OR IGNORE INTO settings (key, value) VALUES (@k, @v);";
            ins.Parameters.AddWithValue("@k", kv.Key);
            ins.Parameters.AddWithValue("@v", kv.Value);
            ins.ExecuteNonQuery();
        }

        // One-time migration: switch legacy 'sumatra' default to 'gdi' so Windows Driver DEVMODE/Staple/Preferences are honored
        using (var chkMig = conn.CreateCommand())
        {
            chkMig.Transaction = tx;
            chkMig.CommandText = "SELECT value FROM settings WHERE key = 'migrated_gdi_engine_v313' LIMIT 1;";
            if (chkMig.ExecuteScalar() == null)
            {
                using var updEng = conn.CreateCommand();
                updEng.Transaction = tx;
                updEng.CommandText = "UPDATE settings SET value = 'gdi', updated_at = CURRENT_TIMESTAMP WHERE key = 'print_engine' AND lower(value) = 'sumatra';";
                updEng.ExecuteNonQuery();

                using var markMig = conn.CreateCommand();
                markMig.Transaction = tx;
                markMig.CommandText = "INSERT OR REPLACE INTO settings (key, value) VALUES ('migrated_gdi_engine_v313', '1');";
                markMig.ExecuteNonQuery();
            }
        }

        // 3. Default price rules
        using (var check = conn.CreateCommand())
        {
            check.Transaction = tx;
            check.CommandText = "SELECT COUNT(*) FROM price_rules;";
            long count = (long)(check.ExecuteScalar() ?? 0L);
            if (count == 0)
            {
                string nowUtc = DateTime.UtcNow.ToString("O");
                var rules = new (string Paper, int Color, int Duplex, double Price)[]
                {
                    ("A4", 0, 0, 250),
                    ("A4", 0, 1, 350),
                    ("A4", 1, 0, 1000),
                    ("A4", 1, 1, 1500),
                    ("A3", 0, 0, 500),
                    ("A3", 0, 1, 700),
                    ("A3", 1, 0, 2000),
                    ("A3", 1, 1, 3000)
                };

                foreach (var r in rules)
                {
                    using var ins = conn.CreateCommand();
                    ins.Transaction = tx;
                    ins.CommandText = """
                        INSERT INTO price_rules (sync_uuid, printer_id, paper, color, duplex, price_per_unit, unit_type, updated_at)
                        VALUES (@uuid, NULL, @paper, @color, @duplex, @price, 'sheet', @now);
                        """;
                    ins.Parameters.AddWithValue("@uuid", $"price-{r.Paper}-{r.Color}-{r.Duplex}-sheet");
                    ins.Parameters.AddWithValue("@paper", r.Paper);
                    ins.Parameters.AddWithValue("@color", r.Color);
                    ins.Parameters.AddWithValue("@duplex", r.Duplex);
                    ins.Parameters.AddWithValue("@price", r.Price);
                    ins.Parameters.AddWithValue("@now", nowUtc);
                    ins.ExecuteNonQuery();
                }
            }
        }

        // 4. Default presets (8 presets matching v2.0.0) - seed only once so deleted presets stay deleted
        using var checkSeedCmd = conn.CreateCommand();
        checkSeedCmd.Transaction = tx;
        checkSeedCmd.CommandText = "SELECT value FROM settings WHERE key = 'presets_seeded' LIMIT 1;";
        var seededObj = checkSeedCmd.ExecuteScalar();
        if (seededObj == null)
        {
            using var countPresetsCmd = conn.CreateCommand();
            countPresetsCmd.Transaction = tx;
            countPresetsCmd.CommandText = "SELECT COUNT(*) FROM presets;";
            long presetCount = (long)(countPresetsCmd.ExecuteScalar() ?? 0L);

            if (presetCount == 0)
            {
                var defaultPresets = new (string Name, string OrigPaper, string Paper, int Fit, int Duplex, int Color, string Layout, int Staple, int Cover, string Tray, int Copies, string Orient, string Note)[]
                {
                    ("📄 Đề thi A4 chuẩn (2 mặt, Đen trắng)", "auto", "A4", 1, 1, 0, "standard", 0, 0, "auto", 1, "auto", "In đề thi / kiểm tra 2 mặt chuẩn A4"),
                    ("📖 Sách Booklet A4 (Gập đôi, Ghim giữa)", "auto", "A4", 1, 2, 0, "booklet", 3, 0, "auto", 1, "auto", "Đóng sách Booklet A4 gập đôi ghim giữa"),
                    ("📖 Sách Booklet A3 (Khổ A3 gập đôi ra sách A4)", "auto", "A3", 1, 2, 0, "booklet", 3, 0, "auto", 1, "auto", "Tài liệu A3 gập đôi thành sách A4"),
                    ("📑 In 2 trang vào 1 mặt (2-Up tiết kiệm giấy)", "auto", "A4", 1, 1, 0, "2up", 0, 0, "auto", 1, "auto", "Ghép 2 trang tài liệu lên 1 mặt giấy"),
                    ("📌 Đề thi A4 kèm 1 ghim góc", "auto", "A4", 1, 1, 0, "standard", 1, 0, "auto", 1, "auto", "Đề thi nhiều trang dập 1 ghim góc trên trái"),
                    ("📌 Tài liệu dày kèm 2 ghim gáy", "auto", "A4", 1, 1, 0, "standard", 2, 0, "auto", 1, "auto", "Tài liệu chuyên đề dập 2 ghim mép gáy"),
                    ("🎨 Bìa Khay 2 + Ruột 2 mặt (Giáo trình)", "auto", "A4", 1, 1, 0, "standard", 0, 1, "tray1", 1, "auto", "Trang 1 lấy từ Khay 2 (giấy bìa), ruột in 2 mặt từ Khay 1"),
                    ("Phiếu học tập (A4, 1 mặt, Đen trắng)", "auto", "A4", 1, 0, 0, "standard", 0, 0, "auto", 1, "auto", "Phiếu học tập hoặc đề 1 mặt đơn")
                };

                string presetNow = DateTime.UtcNow.ToString("O");
                foreach (var p in defaultPresets)
                {
                    using var insP = conn.CreateCommand();
                    insP.Transaction = tx;
                    insP.CommandText = """
                        INSERT INTO presets (sync_uuid, name, printer_id, original_paper, paper, fit_to_paper, duplex, color, layout_mode, staple, cover_mode, tray, copies, orientation, note, updated_at)
                        VALUES (@uuid, @name, NULL, @orig, @paper, @fit, @duplex, @color, @layout, @staple, @cover, @tray, @copies, @orient, @note, @now);
                        """;
                    insP.Parameters.AddWithValue("@uuid", Guid.NewGuid().ToString("N"));
                    insP.Parameters.AddWithValue("@name", p.Name);
                    insP.Parameters.AddWithValue("@orig", p.OrigPaper);
                    insP.Parameters.AddWithValue("@paper", p.Paper);
                    insP.Parameters.AddWithValue("@fit", p.Fit);
                    insP.Parameters.AddWithValue("@duplex", p.Duplex);
                    insP.Parameters.AddWithValue("@color", p.Color);
                    insP.Parameters.AddWithValue("@layout", p.Layout);
                    insP.Parameters.AddWithValue("@staple", p.Staple);
                    insP.Parameters.AddWithValue("@cover", p.Cover);
                    insP.Parameters.AddWithValue("@tray", p.Tray);
                    insP.Parameters.AddWithValue("@copies", p.Copies);
                    insP.Parameters.AddWithValue("@orient", p.Orient);
                    insP.Parameters.AddWithValue("@note", p.Note);
                    insP.Parameters.AddWithValue("@now", presetNow);
                    insP.ExecuteNonQuery();
                }
            }

            using var markSeededCmd = conn.CreateCommand();
            markSeededCmd.Transaction = tx;
            markSeededCmd.CommandText = "INSERT OR REPLACE INTO settings (key, value) VALUES ('presets_seeded', '1');";
            markSeededCmd.ExecuteNonQuery();
        }
    }

    private static void ExecuteNonQuery(SqliteConnection conn, SqliteTransaction tx, string sql)
    {
        using var cmd = conn.CreateCommand();
        cmd.Transaction = tx;
        cmd.CommandText = sql;
        cmd.ExecuteNonQuery();
    }

    private const string BaseSchemaSql = """
        CREATE TABLE IF NOT EXISTS requesters (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sync_uuid TEXT,
            name TEXT NOT NULL,
            type TEXT NOT NULL CHECK(type IN ('teacher', 'class', 'other')),
            department TEXT,
            grade INTEGER,
            student_count INTEGER DEFAULT 0,
            note TEXT,
            active INTEGER NOT NULL DEFAULT 1,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT
        );

        CREATE TABLE IF NOT EXISTS printers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            windows_name TEXT NOT NULL UNIQUE,
            display_name TEXT NOT NULL,
            driver_name TEXT,
            port_name TEXT,
            color_supported INTEGER NOT NULL DEFAULT 0,
            duplex_supported INTEGER NOT NULL DEFAULT 1,
            papers TEXT NOT NULL DEFAULT 'A4,A3',
            default_devmode_b64 TEXT,
            note TEXT,
            active INTEGER NOT NULL DEFAULT 1,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS price_rules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sync_uuid TEXT,
            printer_id INTEGER,
            paper TEXT NOT NULL DEFAULT 'A4',
            color INTEGER NOT NULL DEFAULT 0,
            duplex INTEGER NOT NULL DEFAULT 1,
            price_per_unit REAL NOT NULL DEFAULT 250.0,
            unit_type TEXT NOT NULL DEFAULT 'sheet' CHECK(unit_type IN ('sheet', 'page')),
            effective_from DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT,
            FOREIGN KEY (printer_id) REFERENCES printers(id) ON DELETE SET NULL
        );

        CREATE TABLE IF NOT EXISTS presets (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sync_uuid TEXT,
            name TEXT NOT NULL UNIQUE,
            printer_id INTEGER,
            printer_name TEXT,
            original_paper TEXT NOT NULL DEFAULT 'auto',
            paper TEXT NOT NULL DEFAULT 'A4',
            paper_code INTEGER DEFAULT 0,
            fit_to_paper INTEGER NOT NULL DEFAULT 1,
            duplex INTEGER NOT NULL DEFAULT 1,
            color INTEGER NOT NULL DEFAULT 0,
            layout_mode TEXT NOT NULL DEFAULT 'standard',
            staple INTEGER NOT NULL DEFAULT 0,
            cover_mode INTEGER NOT NULL DEFAULT 0,
            tray TEXT NOT NULL DEFAULT 'auto',
            tray_code INTEGER DEFAULT 0,
            media_type INTEGER DEFAULT 0,
            resolution_dpi INTEGER DEFAULT 0,
            collate_copies INTEGER NOT NULL DEFAULT 1,
            scale_mode TEXT NOT NULL DEFAULT 'fit',
            scale_percent INTEGER NOT NULL DEFAULT 100,
            copies INTEGER NOT NULL DEFAULT 1,
            orientation TEXT NOT NULL DEFAULT 'auto',
            devmode_b64 TEXT,
            driver_summary TEXT,
            note TEXT,
            updated_at TEXT,
            FOREIGN KEY (printer_id) REFERENCES printers(id) ON DELETE SET NULL
        );

        CREATE TABLE IF NOT EXISTS print_jobs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sync_uuid TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT,
            updated_by_machine TEXT,
            machine_name TEXT,
            requester_id INTEGER,
            payer_id INTEGER,
            related_classes TEXT,
            title TEXT NOT NULL,
            file_type TEXT NOT NULL,
            original_file_path TEXT,
            pages INTEGER NOT NULL DEFAULT 1,
            page_range TEXT,
            copies INTEGER NOT NULL DEFAULT 1,
            sheets INTEGER NOT NULL DEFAULT 1,
            sheets_a3 INTEGER NOT NULL DEFAULT 0,
            sheets_a4_regular INTEGER NOT NULL DEFAULT 0,
            sheets_a4_cover INTEGER NOT NULL DEFAULT 0,
            printer_id INTEGER,
            printer_name TEXT,
            original_paper TEXT DEFAULT 'auto',
            paper TEXT NOT NULL DEFAULT 'A4',
            duplex INTEGER NOT NULL DEFAULT 1,
            color INTEGER NOT NULL DEFAULT 0,
            layout_mode TEXT DEFAULT 'standard',
            staple INTEGER DEFAULT 0,
            cover_mode INTEGER DEFAULT 0,
            cover_tray_code INTEGER DEFAULT 0,
            cover_duplex INTEGER DEFAULT 0,
            tray TEXT DEFAULT 'auto',
            media_type TEXT,
            resolution_dpi INTEGER DEFAULT 0,
            orientation TEXT DEFAULT 'auto',
            collate_copies INTEGER DEFAULT 1,
            scale_mode TEXT DEFAULT 'fit',
            print_engine TEXT DEFAULT 'sumatra',
            driver_summary TEXT,
            unit_price REAL NOT NULL DEFAULT 0,
            amount REAL NOT NULL DEFAULT 0,
            amount_override REAL,
            is_free INTEGER NOT NULL DEFAULT 0,
            override_reason TEXT,
            saved_path TEXT,
            pdf_path TEXT,
            status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending', 'printed', 'error', 'cancelled')),
            error_message TEXT,
            paid_status TEXT NOT NULL DEFAULT 'unpaid' CHECK(paid_status IN ('unpaid', 'paid')),
            paid_at DATETIME,
            note TEXT,
            FOREIGN KEY (requester_id) REFERENCES requesters(id) ON DELETE SET NULL,
            FOREIGN KEY (payer_id) REFERENCES requesters(id) ON DELETE SET NULL,
            FOREIGN KEY (printer_id) REFERENCES printers(id) ON DELETE SET NULL
        );

        CREATE TABLE IF NOT EXISTS job_classes (
            job_id INTEGER NOT NULL,
            class_requester_id INTEGER NOT NULL,
            PRIMARY KEY (job_id, class_requester_id),
            FOREIGN KEY (job_id) REFERENCES print_jobs(id) ON DELETE CASCADE,
            FOREIGN KEY (class_requester_id) REFERENCES requesters(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS sync_queue (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            job_id INTEGER NOT NULL,
            operation TEXT NOT NULL DEFAULT 'insert',
            status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending', 'synced', 'failed')),
            retries INTEGER NOT NULL DEFAULT 0,
            error_message TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            synced_at DATETIME,
            FOREIGN KEY (job_id) REFERENCES print_jobs(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS settings (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE INDEX IF NOT EXISTS idx_print_jobs_created_at ON print_jobs(created_at);
        CREATE INDEX IF NOT EXISTS idx_print_jobs_requester ON print_jobs(requester_id);
        CREATE INDEX IF NOT EXISTS idx_print_jobs_status ON print_jobs(status);
        CREATE INDEX IF NOT EXISTS idx_print_jobs_paid_status ON print_jobs(paid_status);
        CREATE INDEX IF NOT EXISTS idx_requesters_name ON requesters(name);
        """;
}
