using Dapper;
using Microsoft.Data.Sqlite;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Data;

public sealed class Repository
{
    private readonly DatabaseService _db;
    private readonly object _cacheLock = new();
    private List<Requester>? _requestersCache;

    static Repository()
    {
        DefaultTypeMap.MatchNamesWithUnderscores = true;
    }

    public Repository(DatabaseService db)
    {
        _db = db;
    }

    public DatabaseService Database => _db;

    public event Action<SyncEvent>? LocalEventGenerated;

    private void RaiseEvent(SyncEvent ev) => LocalEventGenerated?.Invoke(ev);

    // ==================== SETTINGS ====================

    public string GetSetting(string key, string defaultValue = "")
    {
        using var conn = _db.CreateConnection();
        var val = conn.ExecuteScalar<string?>("SELECT value FROM settings WHERE key = @key", new { key });
        return val ?? defaultValue;
    }

    public void SetSetting(string key, string value)
    {
        using var conn = _db.CreateConnection();
        conn.Execute("""
            INSERT INTO settings (key, value, updated_at)
            VALUES (@key, @value, CURRENT_TIMESTAMP)
            ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = CURRENT_TIMESTAMP;
            """, new { key, value });
    }

    public Dictionary<string, string> GetAllSettings()
    {
        using var conn = _db.CreateConnection();
        var rows = conn.Query<(string Key, string Value)>("SELECT key, value FROM settings");
        return rows.ToDictionary(r => r.Key, r => r.Value);
    }

    // ==================== REQUESTERS ====================

    public void InvalidateRequestersCache()
    {
        lock (_cacheLock)
            _requestersCache = null;
    }

    public List<Requester> GetCachedRequesters(bool activeOnly = true)
    {
        lock (_cacheLock)
        {
            if (_requestersCache == null)
            {
                using var conn = _db.CreateConnection();
                var list = conn.Query<Requester>(
                    "SELECT * FROM requesters ORDER BY type ASC, grade ASC, name ASC").ToList();
                foreach (var r in list)
                {
                    r.NameClean = TextHelper.RemoveAccents(r.Name);
                    r.DeptClean = TextHelper.RemoveAccents(r.Department);
                }
                _requestersCache = list;
            }

            return activeOnly
                ? _requestersCache.Where(r => r.Active == 1).ToList()
                : _requestersCache.ToList();
        }
    }

    public List<Requester> SearchRequesters(string? query, string? typeFilter = null)
    {
        var list = GetCachedRequesters(activeOnly: true);
        if (!string.IsNullOrWhiteSpace(typeFilter))
            list = list.Where(r => string.Equals(r.Type, typeFilter, StringComparison.OrdinalIgnoreCase)).ToList();

        if (string.IsNullOrWhiteSpace(query))
            return list;

        string clean = TextHelper.RemoveAccents(query);
        return list.Where(r =>
            r.NameClean.Contains(clean, StringComparison.OrdinalIgnoreCase) ||
            r.DeptClean.Contains(clean, StringComparison.OrdinalIgnoreCase)).ToList();
    }

    public Requester? GetRequesterById(long id)
    {
        using var conn = _db.CreateConnection();
        return conn.QueryFirstOrDefault<Requester>("SELECT * FROM requesters WHERE id = @id", new { id });
    }

    public Requester? GetRequesterByUuidOrName(string? syncUuid, string? name, string? type)
    {
        using var conn = _db.CreateConnection();
        if (!string.IsNullOrWhiteSpace(syncUuid))
        {
            var byUuid = conn.QueryFirstOrDefault<Requester>(
                "SELECT * FROM requesters WHERE sync_uuid = @syncUuid", new { syncUuid });
            if (byUuid != null)
                return byUuid;
        }

        if (!string.IsNullOrWhiteSpace(name))
        {
            return conn.QueryFirstOrDefault<Requester>(
                "SELECT * FROM requesters WHERE LOWER(TRIM(name)) = LOWER(TRIM(@name)) AND LOWER(type) = LOWER(@type)",
                new { name, type = type ?? "other" });
        }

        return null;
    }

    public Requester UpsertRequester(Requester req, bool emitSyncEvent = true)
    {
        if (string.IsNullOrWhiteSpace(req.SyncUuid))
            req.SyncUuid = Guid.NewGuid().ToString("N");
        string nowUtc = DateTime.UtcNow.ToString("O");
        req.UpdatedAt = nowUtc;

        using var conn = _db.CreateConnection();
        if (req.Id > 0)
        {
            conn.Execute("""
                UPDATE requesters
                SET name = @Name, type = @Type, department = @Department, grade = @Grade,
                    student_count = @StudentCount, note = @Note, active = @Active, updated_at = @UpdatedAt
                WHERE id = @Id;
                """, req);
        }
        else
        {
            var existing = conn.QueryFirstOrDefault<Requester>(
                "SELECT * FROM requesters WHERE LOWER(TRIM(name)) = LOWER(TRIM(@Name)) AND LOWER(type) = LOWER(@Type)",
                new { req.Name, req.Type });

            if (existing != null)
            {
                req.Id = existing.Id;
                if (string.IsNullOrWhiteSpace(existing.SyncUuid))
                    existing.SyncUuid = req.SyncUuid;
                else
                    req.SyncUuid = existing.SyncUuid;

                conn.Execute("""
                    UPDATE requesters
                    SET sync_uuid = @SyncUuid, department = COALESCE(@Department, department),
                        grade = COALESCE(@Grade, grade),
                        student_count = CASE WHEN @StudentCount > 0 THEN @StudentCount ELSE student_count END,
                        note = COALESCE(@Note, note), active = @Active, updated_at = @UpdatedAt
                    WHERE id = @Id;
                    """, req);
            }
            else
            {
                req.Id = conn.ExecuteScalar<long>("""
                    INSERT INTO requesters (sync_uuid, name, type, department, grade, student_count, note, active, updated_at)
                    VALUES (@SyncUuid, @Name, @Type, @Department, @Grade, @StudentCount, @Note, @Active, @UpdatedAt);
                    SELECT last_insert_rowid();
                    """, req);
            }
        }

        InvalidateRequestersCache();

        if (emitSyncEvent)
        {
            RaiseEvent(new SyncEvent
            {
                EventType = "requester.upsert",
                SourceMachine = DatabaseService.MachineName,
                CreatedAtUtc = nowUtc,
                Requester = new RequesterSyncDto
                {
                    SyncUuid = req.SyncUuid,
                    Name = req.Name,
                    Type = req.Type,
                    Department = req.Department,
                    Grade = req.Grade,
                    StudentCount = req.StudentCount,
                    Note = req.Note,
                    Active = req.Active,
                    UpdatedAtUtc = nowUtc
                }
            });
        }

        return req;
    }

    public List<Requester> GetRecentRequesters(int limit = 3)
    {
        using var conn = _db.CreateConnection();
        return conn.Query<Requester>("""
            SELECT r.*
            FROM requesters r
            INNER JOIN (
                SELECT requester_id, MAX(created_at) AS last_used
                FROM print_jobs
                WHERE requester_id IS NOT NULL AND status NOT IN ('cancelled', 'error')
                GROUP BY requester_id
                ORDER BY last_used DESC
                LIMIT @limit
            ) recent ON r.id = recent.requester_id
            WHERE r.active = 1
            ORDER BY recent.last_used DESC;
            """, new { limit }).ToList();
    }

    // ==================== PRICE RULES ====================

    public List<PriceRule> GetPriceRules(long? printerId = null)
    {
        using var conn = _db.CreateConnection();
        if (printerId.HasValue)
        {
            return conn.Query<PriceRule>(
                "SELECT * FROM price_rules WHERE printer_id = @printerId OR printer_id IS NULL ORDER BY paper, color, duplex",
                new { printerId }).ToList();
        }
        return conn.Query<PriceRule>("SELECT * FROM price_rules ORDER BY paper, color, duplex").ToList();
    }

    public double GetUnitPrice(long? printerId, string paper, int color, int duplex, string unitType)
    {
        string normPaper = TextHelper.NormalizePaperName(paper);
        using var conn = _db.CreateConnection();

        // 1. Printer-specific rule
        if (printerId.HasValue)
        {
            var specific = conn.ExecuteScalar<double?>("""
                SELECT price_per_unit FROM price_rules
                WHERE printer_id = @printerId AND UPPER(paper) = UPPER(@normPaper)
                  AND color = @color AND duplex = @duplex AND unit_type = @unitType
                ORDER BY id DESC LIMIT 1;
                """, new { printerId, normPaper, color, duplex, unitType });
            if (specific.HasValue)
                return specific.Value;
        }

        // 2. Global rule for unitType
        var global = conn.ExecuteScalar<double?>("""
            SELECT price_per_unit FROM price_rules
            WHERE printer_id IS NULL AND UPPER(paper) = UPPER(@normPaper)
              AND color = @color AND duplex = @duplex AND unit_type = @unitType
            ORDER BY id DESC LIMIT 1;
            """, new { normPaper, color, duplex, unitType });
        if (global.HasValue)
            return global.Value;

        // 3. Global rule fallback any unitType
        var fallback = conn.ExecuteScalar<double?>("""
            SELECT price_per_unit FROM price_rules
            WHERE printer_id IS NULL AND UPPER(paper) = UPPER(@normPaper)
              AND color = @color AND duplex = @duplex
            ORDER BY id DESC LIMIT 1;
            """, new { normPaper, color, duplex });

        return fallback ?? 250.0;
    }

    public void UpdatePriceRule(PriceRule rule, bool emitSyncEvent = true)
    {
        string nowUtc = DateTime.UtcNow.ToString("O");
        if (string.IsNullOrWhiteSpace(rule.SyncUuid))
            rule.SyncUuid = $"price-{rule.Paper}-{rule.Color}-{rule.Duplex}-{rule.UnitType}";
        rule.UpdatedAt = nowUtc;

        using var conn = _db.CreateConnection();
        if (rule.Id > 0)
        {
            conn.Execute("""
                UPDATE price_rules
                SET sync_uuid = @SyncUuid, paper = @Paper, color = @Color, duplex = @Duplex,
                    price_per_unit = @PricePerUnit, unit_type = @UnitType, updated_at = @UpdatedAt
                WHERE id = @Id;
                """, rule);
        }
        else
        {
            var existingId = conn.ExecuteScalar<long?>("""
                SELECT id FROM price_rules
                WHERE ((@PrinterId IS NULL AND printer_id IS NULL) OR printer_id = @PrinterId)
                  AND UPPER(paper) = UPPER(@Paper)
                  AND color = @Color AND duplex = @Duplex AND unit_type = @UnitType
                LIMIT 1;
                """, rule);
            if (existingId.HasValue)
            {
                rule.Id = existingId.Value;
                conn.Execute("""
                    UPDATE price_rules
                    SET sync_uuid = @SyncUuid, price_per_unit = @PricePerUnit, updated_at = @UpdatedAt
                    WHERE id = @Id;
                    """, rule);
            }
            else
            {
                rule.Id = conn.ExecuteScalar<long>("""
                    INSERT INTO price_rules (sync_uuid, printer_id, paper, color, duplex, price_per_unit, unit_type, updated_at)
                    VALUES (@SyncUuid, @PrinterId, @Paper, @Color, @Duplex, @PricePerUnit, @UnitType, @UpdatedAt);
                    SELECT last_insert_rowid();
                    """, rule);
            }
        }

        if (emitSyncEvent)
        {
            RaiseEvent(new SyncEvent
            {
                EventType = "price_rule.upsert",
                SourceMachine = DatabaseService.MachineName,
                CreatedAtUtc = nowUtc,
                PriceRule = new PriceRuleSyncDto
                {
                    SyncUuid = rule.SyncUuid,
                    Paper = rule.Paper,
                    Color = rule.Color,
                    Duplex = rule.Duplex,
                    PricePerUnit = rule.PricePerUnit,
                    UnitType = rule.UnitType,
                    UpdatedAtUtc = nowUtc
                }
            });
        }
    }

    public void ResetDefaultPriceRules()
    {
        using var conn = _db.CreateConnection();
        conn.Execute("DELETE FROM price_rules WHERE printer_id IS NULL;");
        var defaults = new (string Paper, int Color, int Duplex, double Price)[]
        {
            ("A4", 0, 0, 250), ("A4", 0, 1, 350),
            ("A4", 1, 0, 1000), ("A4", 1, 1, 1500),
            ("A3", 0, 0, 500), ("A3", 0, 1, 700),
            ("A3", 1, 0, 2000), ("A3", 1, 1, 3000)
        };
        foreach (var d in defaults)
        {
            UpdatePriceRule(new PriceRule
            {
                SyncUuid = $"price-{d.Paper}-{d.Color}-{d.Duplex}-sheet",
                Paper = d.Paper,
                Color = d.Color,
                Duplex = d.Duplex,
                PricePerUnit = d.Price,
                UnitType = "sheet"
            });
        }
    }

    // ==================== PRINTERS ====================

    public PrinterRecord? GetPrinterByWindowsName(string windowsName)
    {
        if (string.IsNullOrWhiteSpace(windowsName)) return null;
        using var conn = _db.CreateConnection();
        return conn.QueryFirstOrDefault<PrinterRecord>(
            "SELECT * FROM printers WHERE windows_name = @windowsName LIMIT 1;",
            new { windowsName });
    }

    public long SaveOrUpdatePrinter(PrinterRecord printer)
    {
        using var conn = _db.CreateConnection();
        var existing = conn.QueryFirstOrDefault<PrinterRecord>(
            "SELECT * FROM printers WHERE windows_name = @WindowsName LIMIT 1;",
            new { printer.WindowsName });

        if (existing != null)
        {
            printer.Id = existing.Id;
            conn.Execute("""
                UPDATE printers
                SET display_name = @DisplayName,
                    driver_name = @DriverName,
                    port_name = @PortName,
                    color_supported = @ColorSupported,
                    duplex_supported = @DuplexSupported,
                    papers = @Papers,
                    default_devmode_b64 = COALESCE(@DefaultDevmodeB64, default_devmode_b64),
                    note = COALESCE(@Note, note),
                    active = @Active
                WHERE id = @Id;
                """, printer);
            return printer.Id;
        }

        return conn.ExecuteScalar<long>("""
            INSERT INTO printers (windows_name, display_name, driver_name, port_name, color_supported, duplex_supported, papers, default_devmode_b64, note, active)
            VALUES (@WindowsName, @DisplayName, @DriverName, @PortName, @ColorSupported, @DuplexSupported, @Papers, @DefaultDevmodeB64, @Note, @Active);
            SELECT last_insert_rowid();
            """, printer);
    }

    public void UpdateClassStudentCount(long requesterId, int studentCount)
    {
        string nowUtc = DateTime.UtcNow.ToString("O");
        using var conn = _db.CreateConnection();
        conn.Execute("UPDATE requesters SET student_count = @studentCount, updated_at = @nowUtc WHERE id = @requesterId;",
            new { studentCount, nowUtc, requesterId });
        InvalidateRequestersCache();

        var req = GetRequesterById(requesterId);
        if (req != null)
        {
            RaiseEvent(new SyncEvent
            {
                EventType = "requester.upsert",
                SourceMachine = DatabaseService.MachineName,
                CreatedAtUtc = nowUtc,
                Requester = new RequesterSyncDto
                {
                    SyncUuid = req.SyncUuid,
                    Name = req.Name,
                    Type = req.Type,
                    Department = req.Department,
                    Grade = req.Grade,
                    StudentCount = req.StudentCount,
                    Note = req.Note,
                    Active = req.Active,
                    UpdatedAtUtc = nowUtc
                }
            });
        }
    }

    // ==================== PRESETS ====================

    public List<Preset> GetPresets()
    {
        using var conn = _db.CreateConnection();
        return conn.Query<Preset>("SELECT * FROM presets ORDER BY id ASC").ToList();
    }

    public long CreatePreset(Preset preset)
    {
        if (string.IsNullOrWhiteSpace(preset.SyncUuid))
            preset.SyncUuid = Guid.NewGuid().ToString("N");
        preset.UpdatedAt = DateTime.UtcNow.ToString("O");

        using var conn = _db.CreateConnection();
        var existingId = conn.ExecuteScalar<long?>("SELECT id FROM presets WHERE name = @Name LIMIT 1;", new { preset.Name });
        if (existingId.HasValue)
        {
            preset.Id = existingId.Value;
            UpdatePreset(preset);
            return preset.Id;
        }

        preset.Id = conn.ExecuteScalar<long>("""
            INSERT INTO presets (
                sync_uuid, name, printer_id, printer_name, original_paper, paper, paper_code,
                fit_to_paper, duplex, color, layout_mode, staple, cover_mode, cover_tray_code, cover_duplex, tray, tray_code,
                media_type, resolution_dpi, collate_copies, scale_mode, scale_percent, copies,
                orientation, devmode_b64, driver_summary, note, updated_at
            ) VALUES (
                @SyncUuid, @Name, @PrinterId, @PrinterName, @OriginalPaper, @Paper, @PaperCode,
                @FitToPaper, @Duplex, @Color, @LayoutMode, @Staple, @CoverMode, @CoverTrayCode, @CoverDuplex, @Tray, @TrayCode,
                @MediaType, @ResolutionDpi, @CollateCopies, @ScaleMode, @ScalePercent, @Copies,
                @Orientation, @DevmodeB64, @DriverSummary, @Note, @UpdatedAt
            );
            SELECT last_insert_rowid();
            """, preset);
        return preset.Id;
    }

    public void UpdatePreset(Preset preset)
    {
        preset.UpdatedAt = DateTime.UtcNow.ToString("O");
        using var conn = _db.CreateConnection();
        conn.Execute("""
            UPDATE presets
            SET name = @Name, printer_id = @PrinterId, printer_name = @PrinterName,
                original_paper = @OriginalPaper, paper = @Paper, paper_code = @PaperCode,
                fit_to_paper = @FitToPaper, duplex = @Duplex, color = @Color,
                layout_mode = @LayoutMode, staple = @Staple, cover_mode = @CoverMode,
                cover_tray_code = @CoverTrayCode, cover_duplex = @CoverDuplex,
                tray = @Tray, tray_code = @TrayCode, media_type = @MediaType,
                resolution_dpi = @ResolutionDpi, collate_copies = @CollateCopies,
                scale_mode = @ScaleMode, scale_percent = @ScalePercent, copies = @Copies,
                orientation = @Orientation, devmode_b64 = @DevmodeB64,
                driver_summary = @DriverSummary, note = @Note, updated_at = @UpdatedAt
            WHERE id = @Id;
            """, preset);
    }

    public Preset? GetPresetById(long presetId)
    {
        using var conn = _db.CreateConnection();
        return conn.QueryFirstOrDefault<Preset>("SELECT * FROM presets WHERE id = @presetId LIMIT 1;", new { presetId });
    }

    public bool DeletePreset(long presetId)
    {
        using var conn = _db.CreateConnection();
        return conn.Execute("DELETE FROM presets WHERE id = @presetId;", new { presetId }) > 0;
    }

    // ==================== PRINT JOBS ====================

    public PrintJob InsertPrintJob(PrintJob job, bool emitSyncEvent = true)
    {
        if (string.IsNullOrWhiteSpace(job.SyncUuid))
            job.SyncUuid = Guid.NewGuid().ToString("N");
        if (string.IsNullOrWhiteSpace(job.CreatedAt))
            job.CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
        if (string.IsNullOrWhiteSpace(job.MachineName))
            job.MachineName = DatabaseService.MachineName;

        if (job.SheetsA3 + job.SheetsA4Regular + job.SheetsA4Cover == 0 && job.Sheets > 0)
        {
            var (a3, a4Reg, a4Cov) = PaperBreakdownHelper.ResolveJobPaperBreakdown(job);
            job.SheetsA3 = a3;
            job.SheetsA4Regular = a4Reg;
            job.SheetsA4Cover = a4Cov;
        }

        string nowUtc = DateTime.UtcNow.ToString("O");
        job.UpdatedAt = nowUtc;
        job.UpdatedByMachine = DatabaseService.MachineName;

        using var conn = _db.CreateConnection();
        job.Id = conn.ExecuteScalar<long>("""
            INSERT INTO print_jobs (
                sync_uuid, created_at, updated_at, updated_by_machine, machine_name,
                requester_id, payer_id, related_classes, title, file_type, original_file_path,
                pages, page_range, copies, sheets, sheets_a3, sheets_a4_regular, sheets_a4_cover,
                printer_id, printer_name, original_paper, paper,
                duplex, color, layout_mode, staple, cover_mode, cover_tray_code, cover_duplex,
                tray, media_type, resolution_dpi,
                orientation, collate_copies, scale_mode, print_engine, driver_summary,
                unit_price, amount, amount_override, is_free, override_reason,
                saved_path, pdf_path, status, error_message, paid_status, paid_at, note
            ) VALUES (
                @SyncUuid, @CreatedAt, @UpdatedAt, @UpdatedByMachine, @MachineName,
                @RequesterId, @PayerId, @RelatedClasses, @Title, @FileType, @OriginalFilePath,
                @Pages, @PageRange, @Copies, @Sheets, @SheetsA3, @SheetsA4Regular, @SheetsA4Cover,
                @PrinterId, @PrinterName, @OriginalPaper, @Paper,
                @Duplex, @Color, @LayoutMode, @Staple, @CoverMode, @CoverTrayCode, @CoverDuplex,
                @Tray, @MediaType, @ResolutionDpi,
                @Orientation, @CollateCopies, @ScaleMode, @PrintEngine, @DriverSummary,
                @UnitPrice, @Amount, @AmountOverride, @IsFree, @OverrideReason,
                @SavedPath, @PdfPath, @Status, @ErrorMessage, @PaidStatus, @PaidAt, @Note
            );
            SELECT last_insert_rowid();
            """, job);

        conn.Execute("INSERT INTO sync_queue (job_id, operation, status) VALUES (@Id, 'insert', 'pending');", new { job.Id });

        if (emitSyncEvent)
        {
            Requester? req = job.RequesterId.HasValue ? GetRequesterById(job.RequesterId.Value) : null;
            RaiseEvent(BuildJobUpsertEvent(job, req, nowUtc));
        }

        return job;
    }

    public PrintJob? GetPrintJobById(long jobId)
    {
        using var conn = _db.CreateConnection();
        return conn.QueryFirstOrDefault<PrintJob>("""
            SELECT j.*, r.name AS RequesterName, r.type AS RequesterType
            FROM print_jobs j
            LEFT JOIN requesters r ON j.requester_id = r.id
            WHERE j.id = @jobId;
            """, new { jobId });
    }

    public List<PrintJob> GetPrintJobs(string? search = null, string? paidFilter = null, string? machineFilter = null, int limit = 500, string? timeFilter = null)
    {
        using var conn = _db.CreateConnection();
        var sql = """
            SELECT j.*, r.name AS RequesterName, r.type AS RequesterType
            FROM print_jobs j
            LEFT JOIN requesters r ON j.requester_id = r.id
            WHERE 1=1
            """;

        if (timeFilter == "today")
            sql += " AND date(j.created_at) = date('now', 'localtime')";
        else if (timeFilter == "week")
            sql += " AND j.created_at >= date('now', '-7 days', 'localtime')";
        else if (timeFilter == "month")
            sql += " AND j.created_at >= date('now', 'start of month', 'localtime')";

        var parameters = new DynamicParameters();
        if (!string.IsNullOrWhiteSpace(paidFilter) && paidFilter != "all")
        {
            sql += " AND j.paid_status = @paidFilter";
            parameters.Add("paidFilter", paidFilter);
        }
        if (!string.IsNullOrWhiteSpace(machineFilter) && machineFilter != "all")
        {
            sql += " AND j.machine_name = @machineFilter";
            parameters.Add("machineFilter", machineFilter);
        }
        bool hasSearch = !string.IsNullOrWhiteSpace(search);
        sql += " ORDER BY j.id DESC";
        if (!hasSearch)
        {
            sql += " LIMIT @limit";
            parameters.Add("limit", limit);
        }

        var rows = conn.Query<PrintJob>(sql, parameters).ToList();
        foreach (var j in rows)
        {
            if (j.SheetsA3 + j.SheetsA4Regular + j.SheetsA4Cover == 0 && j.Sheets > 0)
            {
                var (a3, a4Reg, a4Cov) = PaperBreakdownHelper.ResolveJobPaperBreakdown(j);
                j.SheetsA3 = a3;
                j.SheetsA4Regular = a4Reg;
                j.SheetsA4Cover = a4Cov;
            }
        }
        if (hasSearch)
        {
            string clean = TextHelper.RemoveAccents(search);
            rows = rows.Where(j =>
                TextHelper.RemoveAccents(j.Title).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.RequesterName).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.PrinterName).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.RelatedClasses).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.Paper).Contains(clean, StringComparison.OrdinalIgnoreCase))
                .Take(limit)
                .ToList();
        }
        return rows;
    }

    public HistoryPaperSummary GetPrintJobsSummary(string? search = null, string? paidFilter = null, string? machineFilter = null, string? timeFilter = null)
    {
        using var conn = _db.CreateConnection();
        var sql = """
            SELECT j.*, r.name AS RequesterName, r.type AS RequesterType
            FROM print_jobs j
            LEFT JOIN requesters r ON j.requester_id = r.id
            WHERE j.status NOT IN ('cancelled', 'error')
            """;

        if (timeFilter == "today")
            sql += " AND date(j.created_at) = date('now', 'localtime')";
        else if (timeFilter == "week")
            sql += " AND j.created_at >= date('now', '-7 days', 'localtime')";
        else if (timeFilter == "month")
            sql += " AND j.created_at >= date('now', 'start of month', 'localtime')";

        var parameters = new DynamicParameters();
        if (!string.IsNullOrWhiteSpace(paidFilter) && paidFilter != "all")
        {
            sql += " AND j.paid_status = @paidFilter";
            parameters.Add("paidFilter", paidFilter);
        }
        if (!string.IsNullOrWhiteSpace(machineFilter) && machineFilter != "all")
        {
            sql += " AND j.machine_name = @machineFilter";
            parameters.Add("machineFilter", machineFilter);
        }

        var rows = conn.Query<PrintJob>(sql, parameters).ToList();
        if (!string.IsNullOrWhiteSpace(search))
        {
            string clean = TextHelper.RemoveAccents(search);
            rows = rows.Where(j =>
                TextHelper.RemoveAccents(j.Title).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.RequesterName).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.PrinterName).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.RelatedClasses).Contains(clean, StringComparison.OrdinalIgnoreCase) ||
                TextHelper.RemoveAccents(j.Paper).Contains(clean, StringComparison.OrdinalIgnoreCase)).ToList();
        }

        var summary = new HistoryPaperSummary { ValidJobs = rows.Count };
        foreach (var j in rows)
        {
            var (a3, a4Reg, a4Cov) = PaperBreakdownHelper.ResolveJobPaperBreakdown(j);
            summary.TotalSheetsA3 += a3;
            summary.TotalSheetsA4Regular += a4Reg;
            summary.TotalSheetsA4Cover += a4Cov;
            summary.TotalSheets += j.Sheets;
            summary.TotalAmount += j.Amount;
        }
        return summary;
    }

    public List<string> GetDistinctMachines()
    {
        using var conn = _db.CreateConnection();
        return conn.Query<string>(
            "SELECT DISTINCT machine_name FROM print_jobs WHERE machine_name IS NOT NULL AND machine_name != '' ORDER BY machine_name").ToList();
    }

    public void UpdateJobStatus(long jobId, string status, bool emitSyncEvent = true)
    {
        string nowUtc = DateTime.UtcNow.ToString("O");
        string machine = DatabaseService.MachineName;

        using var conn = _db.CreateConnection();
        conn.Execute("""
            UPDATE print_jobs
            SET status = @status, updated_at = @nowUtc, updated_by_machine = @machine
            WHERE id = @jobId;
            """, new { status, nowUtc, machine, jobId });

        conn.Execute("INSERT INTO sync_queue (job_id, operation, status) VALUES (@jobId, 'update', 'pending');", new { jobId });

        if (emitSyncEvent)
        {
            var job = conn.QueryFirstOrDefault<PrintJob>("SELECT * FROM print_jobs WHERE id = @jobId", new { jobId });
            if (job != null)
            {
                RaiseEvent(new SyncEvent
                {
                    EventType = "job.payment_status",
                    SourceMachine = machine,
                    CreatedAtUtc = nowUtc,
                    Payment = new JobPaymentSyncDto
                    {
                        JobSyncUuid = job.SyncUuid,
                        Status = job.Status,
                        PaidStatus = job.PaidStatus,
                        PaidAt = job.PaidAt,
                        UpdatedAtUtc = nowUtc,
                        UpdatedByMachine = machine
                    }
                });
            }
        }
    }

    public void MarkJobsPaid(IEnumerable<long>? jobIds = null, long? requesterId = null, bool emitSyncEvent = true)
    {
        string paidAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
        string nowUtc = DateTime.UtcNow.ToString("O");
        string machine = DatabaseService.MachineName;

        using var conn = _db.CreateConnection();
        var affected = new List<PrintJob>();

        if (jobIds != null)
        {
            var ids = jobIds.Distinct().ToList();
            if (ids.Count > 0)
            {
                affected = conn.Query<PrintJob>(
                    "SELECT * FROM print_jobs WHERE id IN @ids AND status NOT IN ('cancelled', 'error')",
                    new { ids }).ToList();
                if (affected.Count > 0)
                {
                    conn.Execute("""
                        UPDATE print_jobs
                        SET paid_status = 'paid', paid_at = @paidAt, updated_at = @nowUtc, updated_by_machine = @machine
                        WHERE id IN @ids AND status NOT IN ('cancelled', 'error');
                        """, new { paidAt, nowUtc, machine, ids = affected.Select(a => a.Id).ToList() });
                }
            }
        }
        else if (requesterId.HasValue)
        {
            affected = conn.Query<PrintJob>("""
                SELECT * FROM print_jobs
                WHERE requester_id = @requesterId AND paid_status = 'unpaid' AND status NOT IN ('cancelled', 'error');
                """, new { requesterId }).ToList();

            if (affected.Count > 0)
            {
                conn.Execute("""
                    UPDATE print_jobs
                    SET paid_status = 'paid', paid_at = @paidAt, updated_at = @nowUtc, updated_by_machine = @machine
                    WHERE requester_id = @requesterId AND paid_status = 'unpaid' AND status NOT IN ('cancelled', 'error');
                    """, new { paidAt, nowUtc, machine, requesterId });
            }
        }

        foreach (var j in affected)
        {
            conn.Execute("INSERT INTO sync_queue (job_id, operation, status) VALUES (@Id, 'update', 'pending');", new { j.Id });
            if (emitSyncEvent)
            {
                RaiseEvent(new SyncEvent
                {
                    EventType = "job.payment_status",
                    SourceMachine = machine,
                    CreatedAtUtc = nowUtc,
                    Payment = new JobPaymentSyncDto
                    {
                        JobSyncUuid = j.SyncUuid,
                        Status = j.Status,
                        PaidStatus = "paid",
                        PaidAt = paidAt,
                        UpdatedAtUtc = nowUtc,
                        UpdatedByMachine = machine
                    }
                });
            }
        }
    }

    public void MarkSyncQueueSynced()
    {
        using var conn = _db.CreateConnection();
        conn.Execute("UPDATE sync_queue SET status = 'synced', synced_at = CURRENT_TIMESTAMP WHERE status IN ('pending', 'failed');");
    }

    public void MarkSyncQueueFailed(string errorMessage)
    {
        using var conn = _db.CreateConnection();
        conn.Execute("""
            UPDATE sync_queue
            SET status = 'failed', retries = retries + 1, error_message = @errorMessage
            WHERE status = 'pending';
            """, new { errorMessage });
    }

    public static SyncEvent BuildJobUpsertEvent(PrintJob job, Requester? req, string? timestampUtc = null)
    {
        string ts = timestampUtc ?? job.UpdatedAt ?? DateTime.UtcNow.ToString("O");
        return new SyncEvent
        {
            EventType = "job.upsert",
            SourceMachine = DatabaseService.MachineName,
            CreatedAtUtc = ts,
            Job = new PrintJobSyncDto
            {
                SyncUuid = job.SyncUuid,
                CreatedAt = job.CreatedAt,
                UpdatedAtUtc = ts,
                MachineName = job.MachineName,
                UpdatedByMachine = job.UpdatedByMachine ?? DatabaseService.MachineName,
                RequesterSyncUuid = req?.SyncUuid,
                RequesterName = req?.Name ?? job.RequesterName,
                RequesterType = req?.Type ?? job.RequesterType ?? "other",
                RelatedClasses = job.RelatedClasses,
                Title = job.Title,
                FileType = job.FileType,
                OriginalFilePath = job.OriginalFilePath,
                Pages = job.Pages,
                PageRange = job.PageRange,
                Copies = job.Copies,
                Sheets = job.Sheets,
                SheetsA3 = job.SheetsA3,
                SheetsA4Regular = job.SheetsA4Regular,
                SheetsA4Cover = job.SheetsA4Cover,
                MediaType = job.MediaType,
                PrinterName = job.PrinterName,
                OriginalPaper = job.OriginalPaper,
                Paper = job.Paper,
                Duplex = job.Duplex,
                Color = job.Color,
                LayoutMode = job.LayoutMode,
                Staple = job.Staple,
                CoverMode = job.CoverMode,
                CoverTrayCode = job.CoverTrayCode,
                CoverDuplex = job.CoverDuplex,
                Tray = job.Tray,
                Orientation = job.Orientation,
                UnitPrice = job.UnitPrice,
                Amount = job.Amount,
                AmountOverride = job.AmountOverride,
                IsFree = job.IsFree,
                OverrideReason = job.OverrideReason,
                SavedPath = job.SavedPath,
                PdfPath = job.PdfPath,
                Status = job.Status,
                PaidStatus = job.PaidStatus,
                PaidAt = job.PaidAt,
                Note = job.Note
            }
        };
    }
}
