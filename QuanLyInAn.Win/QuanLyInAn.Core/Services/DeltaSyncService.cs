using System.Text.Json;
using Dapper;
using Microsoft.Data.Sqlite;
using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Core.Services;

public sealed class DeltaSyncService : IDisposable
{
    private readonly DatabaseService _db;
    private readonly Repository _repo;
    private readonly object _syncLock = new();
    private readonly object _timerLock = new();
    private FileSystemWatcher? _watcher;
    private Timer? _debounceTimer;
    private bool _disposed;

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        WriteIndented = true,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase
    };

    public DeltaSyncService(DatabaseService db, Repository repo)
    {
        _db = db;
        _repo = repo;
        _repo.LocalEventGenerated += OnLocalEventGenerated;
    }

    public event Action<string>? SyncActivityLogged;
    public event Action<int>? RemoteChangesApplied;

    public string GetCloudFolder() => _repo.GetSetting("cloud_sync_folder", "").Trim();

    public void SetCloudFolder(string folderPath)
    {
        _repo.SetSetting("cloud_sync_folder", folderPath.Trim());
        if (IsAutoSyncEnabled())
            StartWatching();
    }

    public bool IsAutoSyncEnabled() => _repo.GetSetting("cloud_auto_sync", "1") == "1";

    public void SetAutoSyncEnabled(bool enabled)
    {
        _repo.SetSetting("cloud_auto_sync", enabled ? "1" : "0");
        if (enabled) StartWatching();
        else StopWatching();
    }

    public string GetEventsFolder(string? cloudFolder = null)
    {
        string root = string.IsNullOrWhiteSpace(cloudFolder) ? GetCloudFolder() : cloudFolder;
        return string.IsNullOrWhiteSpace(root) ? string.Empty : Path.Combine(root, "events");
    }

    private void OnLocalEventGenerated(SyncEvent ev)
    {
        string cloudFolder = GetCloudFolder();
        if (string.IsNullOrWhiteSpace(cloudFolder) || !Directory.Exists(cloudFolder))
            return;

        try
        {
            PublishEvent(ev, cloudFolder);
        }
        catch (Exception ex)
        {
            SyncActivityLogged?.Invoke($"Không gửi được dữ liệu đồng bộ: {ex.Message}");
        }
    }

    public string PublishEvent(SyncEvent ev, string? cloudFolder = null)
    {
        string eventsDir = GetEventsFolder(cloudFolder);
        if (string.IsNullOrWhiteSpace(eventsDir))
            throw new InvalidOperationException("Chưa chọn thư mục đồng bộ (OneDrive hoặc Google Drive).");

        Directory.CreateDirectory(eventsDir);
        string safeMachine = TextHelper.SanitizeFilename(ev.SourceMachine, unaccent: true, maxLen: 24);
        string fileName = $"{DateTime.UtcNow:yyyyMMddTHHmmssfff}_{safeMachine}_{ev.EventId}.json";
        string targetPath = Path.Combine(eventsDir, fileName);
        string tmpPath = targetPath + ".tmp";

        // Record as applied BEFORE moving into place so FileSystemWatcher cannot race & re-apply our own event
        RecordAppliedEvent(ev.EventId, ev.SourceMachine, ev.EventType);
        string json = JsonSerializer.Serialize(ev, JsonOpts);
        File.WriteAllText(tmpPath, json);
        File.Move(tmpPath, targetPath, overwrite: true);
        string actionName = ev.EventType switch
        {
            "job.upsert" => "lượt in mới",
            "job.payment_status" => "trạng thái thu tiền",
            "requester.upsert" => "danh sách giáo viên/lớp",
            "price_rule.upsert" => "bảng giá",
            _ => "thay đổi"
        };
        SyncActivityLogged?.Invoke($"Đã gửi {actionName} từ máy {ev.SourceMachine}.");
        return targetPath;
    }

    public void StartWatching()
    {
        StopWatching();

        string cloudFolder = GetCloudFolder();
        if (string.IsNullOrWhiteSpace(cloudFolder) || !Directory.Exists(cloudFolder) || !IsAutoSyncEnabled())
            return;

        string eventsDir = GetEventsFolder(cloudFolder);
        Directory.CreateDirectory(eventsDir);

        _watcher = new FileSystemWatcher(eventsDir, "*.json")
        {
            IncludeSubdirectories = false,
            NotifyFilter = NotifyFilters.FileName | NotifyFilters.LastWrite | NotifyFilters.CreationTime
        };

        _watcher.Created += (_, _) => ScheduleDebouncedSync();
        _watcher.Renamed += (_, _) => ScheduleDebouncedSync();
        _watcher.Changed += (_, _) => ScheduleDebouncedSync();
        _watcher.Error += (_, args) =>
        {
            SyncActivityLogged?.Invoke($"Kết nối thư mục đồng bộ tạm gián đoạn: {args.GetException()?.Message}");
            ScheduleDebouncedSync();
        };
        _watcher.EnableRaisingEvents = true;

        SyncActivityLogged?.Invoke($"Đang tự động theo dõi thư mục đồng bộ: {cloudFolder}");
    }

    public void StopWatching()
    {
        if (_watcher != null)
        {
            _watcher.EnableRaisingEvents = false;
            _watcher.Dispose();
            _watcher = null;
        }
        lock (_timerLock)
        {
            _debounceTimer?.Dispose();
            _debounceTimer = null;
        }
    }

    private void ScheduleDebouncedSync()
    {
        lock (_timerLock)
        {
            _debounceTimer?.Dispose();
            _debounceTimer = new Timer(_ =>
            {
                try
                {
                    SyncNow();
                }
                catch { }
            }, null, 450, Timeout.Infinite);
        }
    }

    public (bool Success, int AppliedCount, string Message) SyncNow(string? cloudFolder = null)
    {
        lock (_syncLock)
        {
            string root = string.IsNullOrWhiteSpace(cloudFolder) ? GetCloudFolder() : cloudFolder;
            if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
                return (false, 0, "Chưa chọn thư mục đồng bộ (OneDrive / Google Drive) hoặc thư mục không tồn tại.");

            string eventsDir = GetEventsFolder(root);
            if (!Directory.Exists(eventsDir))
            {
                Directory.CreateDirectory(eventsDir);
                return (true, 0, "Thư mục đồng bộ đã sẵn sàng.");
            }

            string[] files = Directory.GetFiles(eventsDir, "*.json")
                .OrderBy(Path.GetFileName, StringComparer.Ordinal)
                .ToArray();

            int appliedCount = 0;
            int skippedErrors = 0;

            foreach (string file in files)
            {
                SyncEvent? ev = ReadEventWithRetry(file);
                if (ev == null)
                {
                    skippedErrors++;
                    continue;
                }

                if (IsEventApplied(ev.EventId))
                    continue;

                if (ApplyEvent(ev))
                {
                    appliedCount++;
                }
            }

            if (appliedCount > 0)
            {
                _repo.InvalidateRequestersCache();
                RemoteChangesApplied?.Invoke(appliedCount);
                SyncActivityLogged?.Invoke($"Đã nhận {appliedCount} thay đổi mới từ máy khác.");
            }

            string msg = appliedCount > 0
                ? $"Đã đồng bộ {appliedCount} thay đổi mới."
                : "Dữ liệu giữa các máy đã giống nhau.";

            if (skippedErrors > 0)
                msg += $" (có {skippedErrors} mục đang tải xuống, sẽ tự cập nhật sau)";

            return (true, appliedCount, msg);
        }
    }

    public (bool Success, int ExportedCount, string Message) ExportAllLocalDataToCloud(string? cloudFolder = null)
    {
        string root = string.IsNullOrWhiteSpace(cloudFolder) ? GetCloudFolder() : cloudFolder;
        if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
            return (false, 0, "Chưa cấu hình hoặc không tìm thấy thư mục đám mây.");

        int count = 0;
        string nowUtc = DateTime.UtcNow.ToString("O");

        // 1. Export all requesters
        foreach (var req in _repo.GetCachedRequesters(activeOnly: false))
        {
            var ev = new SyncEvent
            {
                EventType = "requester.upsert",
                SourceMachine = DatabaseService.MachineName,
                CreatedAtUtc = req.UpdatedAt ?? nowUtc,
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
                    UpdatedAtUtc = req.UpdatedAt ?? nowUtc
                }
            };
            PublishEvent(ev, root);
            count++;
        }

        // 2. Export all price rules
        foreach (var rule in _repo.GetPriceRules())
        {
            var ev = new SyncEvent
            {
                EventType = "price_rule.upsert",
                SourceMachine = DatabaseService.MachineName,
                CreatedAtUtc = rule.UpdatedAt ?? nowUtc,
                PriceRule = new PriceRuleSyncDto
                {
                    SyncUuid = rule.SyncUuid,
                    Paper = rule.Paper,
                    Color = rule.Color,
                    Duplex = rule.Duplex,
                    PricePerUnit = rule.PricePerUnit,
                    UnitType = rule.UnitType,
                    UpdatedAtUtc = rule.UpdatedAt ?? nowUtc
                }
            };
            PublishEvent(ev, root);
            count++;
        }

        // 3. Export all print jobs
        using var conn = _db.CreateConnection();
        var jobs = conn.Query<PrintJob>("""
            SELECT j.*, r.name AS RequesterName, r.type AS RequesterType
            FROM print_jobs j
            LEFT JOIN requesters r ON j.requester_id = r.id
            ORDER BY j.id ASC;
            """).ToList();

        foreach (var job in jobs)
        {
            Requester? req = job.RequesterId.HasValue ? _repo.GetRequesterById(job.RequesterId.Value) : null;
            var ev = Repository.BuildJobUpsertEvent(job, req, job.UpdatedAt ?? nowUtc);
            PublishEvent(ev, root);
            count++;
        }

        string msg = $"Đã gửi toàn bộ {count} mục dữ liệu từ máy {DatabaseService.MachineName} để máy khác nhận.";
        SyncActivityLogged?.Invoke(msg);
        return (true, count, msg);
    }

    public int GetAppliedEventCount()
    {
        using var conn = _db.CreateConnection();
        return conn.ExecuteScalar<int>("SELECT COUNT(*) FROM applied_sync_events;");
    }

    private static SyncEvent? ReadEventWithRetry(string filePath)
    {
        for (int attempt = 0; attempt < 5; attempt++)
        {
            try
            {
                string json = File.ReadAllText(filePath);
                if (string.IsNullOrWhiteSpace(json))
                    return null;
                return JsonSerializer.Deserialize<SyncEvent>(json, JsonOpts);
            }
            catch (IOException)
            {
                Thread.Sleep(300);
            }
            catch
            {
                return null;
            }
        }
        return null;
    }

    private bool IsEventApplied(string eventId)
    {
        using var conn = _db.CreateConnection();
        return conn.ExecuteScalar<int>(
            "SELECT COUNT(*) FROM applied_sync_events WHERE event_id = @eventId;",
            new { eventId }) > 0;
    }

    private void RecordAppliedEvent(string eventId, string sourceMachine, string eventType)
    {
        using var conn = _db.CreateConnection();
        conn.Execute("""
            INSERT OR IGNORE INTO applied_sync_events (event_id, source_machine, event_type, applied_at)
            VALUES (@eventId, @sourceMachine, @eventType, @appliedAt);
            """, new
        {
            eventId,
            sourceMachine,
            eventType,
            appliedAt = DateTime.UtcNow.ToString("O")
        });
    }

    private bool ApplyEvent(SyncEvent ev)
    {
        using var conn = _db.CreateConnection();
        using var tx = conn.BeginTransaction();

        try
        {
            switch (ev.EventType)
            {
                case "requester.upsert" when ev.Requester != null:
                    ApplyRequesterUpsert(conn, tx, ev.Requester);
                    break;

                case "price_rule.upsert" when ev.PriceRule != null:
                    ApplyPriceRuleUpsert(conn, tx, ev.PriceRule);
                    break;

                case "job.upsert" when ev.Job != null:
                    ApplyJobUpsert(conn, tx, ev.Job);
                    break;

                case "job.payment_status" when ev.Payment != null:
                    ApplyJobPaymentStatus(conn, tx, ev.Payment);
                    break;
            }

            conn.Execute("""
                INSERT OR IGNORE INTO applied_sync_events (event_id, source_machine, event_type, applied_at)
                VALUES (@eventId, @sourceMachine, @eventType, @appliedAt);
                """, new
            {
                eventId = ev.EventId,
                sourceMachine = ev.SourceMachine,
                eventType = ev.EventType,
                appliedAt = DateTime.UtcNow.ToString("O")
            }, tx);

            tx.Commit();
            return true;
        }
        catch
        {
            tx.Rollback();
            return false;
        }
    }

    private static long ResolveOrCreateRequesterId(SqliteConnection conn, SqliteTransaction tx, string? syncUuid, string? name, string? type)
    {
        if (!string.IsNullOrWhiteSpace(syncUuid))
        {
            long? byUuid = conn.ExecuteScalar<long?>(
                "SELECT id FROM requesters WHERE sync_uuid = @syncUuid LIMIT 1;",
                new { syncUuid }, tx);
            if (byUuid.HasValue)
                return byUuid.Value;
        }

        if (!string.IsNullOrWhiteSpace(name))
        {
            string normType = string.IsNullOrWhiteSpace(type) ? "other" : type.Trim().ToLowerInvariant();
            long? byName = conn.ExecuteScalar<long?>(
                "SELECT id FROM requesters WHERE LOWER(TRIM(name)) = LOWER(TRIM(@name)) AND LOWER(type) = LOWER(@normType) LIMIT 1;",
                new { name, normType }, tx);
            if (byName.HasValue)
                return byName.Value;

            string newUuid = string.IsNullOrWhiteSpace(syncUuid) ? Guid.NewGuid().ToString("N") : syncUuid;
            return conn.ExecuteScalar<long>("""
                INSERT INTO requesters (sync_uuid, name, type, active, updated_at)
                VALUES (@newUuid, @name, @normType, 1, @now);
                SELECT last_insert_rowid();
                """, new { newUuid, name = name.Trim(), normType, now = DateTime.UtcNow.ToString("O") }, tx);
        }

        return 0;
    }

    private static void ApplyRequesterUpsert(SqliteConnection conn, SqliteTransaction tx, RequesterSyncDto dto)
    {
        var existing = conn.QueryFirstOrDefault<Requester>(
            "SELECT * FROM requesters WHERE sync_uuid = @SyncUuid OR (LOWER(TRIM(name)) = LOWER(TRIM(@Name)) AND LOWER(type) = LOWER(@Type)) LIMIT 1;",
            new { dto.SyncUuid, dto.Name, dto.Type }, tx);

        if (existing == null)
        {
            conn.Execute("""
                INSERT INTO requesters (sync_uuid, name, type, department, grade, student_count, note, active, updated_at)
                VALUES (@SyncUuid, @Name, @Type, @Department, @Grade, @StudentCount, @Note, @Active, @UpdatedAtUtc);
                """, dto, tx);
            return;
        }

        if (IsNewerOrEqual(dto.UpdatedAtUtc, existing.UpdatedAt))
        {
            conn.Execute("""
                UPDATE requesters
                SET sync_uuid = @SyncUuid,
                    name = @Name,
                    type = @Type,
                    department = COALESCE(@Department, department),
                    grade = COALESCE(@Grade, grade),
                    student_count = CASE WHEN @StudentCount > 0 THEN @StudentCount ELSE student_count END,
                    note = COALESCE(@Note, note),
                    active = @Active,
                    updated_at = @UpdatedAtUtc
                WHERE id = @Id;
                """, new
            {
                dto.SyncUuid,
                dto.Name,
                dto.Type,
                dto.Department,
                dto.Grade,
                dto.StudentCount,
                dto.Note,
                dto.Active,
                dto.UpdatedAtUtc,
                existing.Id
            }, tx);
        }
    }

    private static void ApplyPriceRuleUpsert(SqliteConnection conn, SqliteTransaction tx, PriceRuleSyncDto dto)
    {
        var existing = conn.QueryFirstOrDefault<PriceRule>("""
            SELECT * FROM price_rules
            WHERE sync_uuid = @SyncUuid
               OR (printer_id IS NULL AND UPPER(paper) = UPPER(@Paper) AND color = @Color AND duplex = @Duplex AND unit_type = @UnitType)
            LIMIT 1;
            """, new { dto.SyncUuid, dto.Paper, dto.Color, dto.Duplex, dto.UnitType }, tx);

        if (existing == null)
        {
            conn.Execute("""
                INSERT INTO price_rules (sync_uuid, printer_id, paper, color, duplex, price_per_unit, unit_type, updated_at)
                VALUES (@SyncUuid, NULL, @Paper, @Color, @Duplex, @PricePerUnit, @UnitType, @UpdatedAtUtc);
                """, dto, tx);
            return;
        }

        if (IsNewerOrEqual(dto.UpdatedAtUtc, existing.UpdatedAt))
        {
            conn.Execute("""
                UPDATE price_rules
                SET sync_uuid = @SyncUuid,
                    price_per_unit = @PricePerUnit,
                    updated_at = @UpdatedAtUtc
                WHERE id = @Id;
                """, new { dto.SyncUuid, dto.PricePerUnit, dto.UpdatedAtUtc, existing.Id }, tx);
        }
    }

    private static void ApplyJobUpsert(SqliteConnection conn, SqliteTransaction tx, PrintJobSyncDto dto)
    {
        long reqId = ResolveOrCreateRequesterId(conn, tx, dto.RequesterSyncUuid, dto.RequesterName, dto.RequesterType);
        long? requesterId = reqId > 0 ? reqId : null;

        var existing = conn.QueryFirstOrDefault<PrintJob>(
            "SELECT * FROM print_jobs WHERE sync_uuid = @SyncUuid LIMIT 1;",
            new { dto.SyncUuid }, tx);

        var (a3, a4Reg, a4Cov) = PaperBreakdownHelper.ResolveJobPaperBreakdown(
            dto.SheetsA3, dto.SheetsA4Regular, dto.SheetsA4Cover,
            dto.Sheets, dto.Paper, dto.Pages, dto.Copies,
            dto.Duplex, dto.LayoutMode, dto.CoverMode, dto.CoverDuplex, dto.MediaType);

        if (existing == null)
        {
            conn.Execute("""
                INSERT INTO print_jobs (
                    sync_uuid, created_at, updated_at, updated_by_machine, machine_name,
                    requester_id, related_classes, title, file_type, original_file_path,
                    pages, page_range, copies, sheets, sheets_a3, sheets_a4_regular, sheets_a4_cover,
                    printer_name, original_paper, paper,
                    duplex, color, layout_mode, staple, cover_mode, cover_tray_code, cover_duplex,
                    tray, media_type, orientation,
                    unit_price, amount, amount_override, is_free, override_reason,
                    saved_path, pdf_path, status, paid_status, paid_at, note
                ) VALUES (
                    @SyncUuid, @CreatedAt, @UpdatedAtUtc, @UpdatedByMachine, @MachineName,
                    @requesterId, @RelatedClasses, @Title, @FileType, @OriginalFilePath,
                    @Pages, @PageRange, @Copies, @Sheets, @a3, @a4Reg, @a4Cov,
                    @PrinterName, @OriginalPaper, @Paper,
                    @Duplex, @Color, @LayoutMode, @Staple, @CoverMode, @CoverTrayCode, @CoverDuplex,
                    @Tray, @MediaType, @Orientation,
                    @UnitPrice, @Amount, @AmountOverride, @IsFree, @OverrideReason,
                    @SavedPath, @PdfPath, @Status, @PaidStatus, @PaidAt, @Note
                );
                """, new
            {
                dto.SyncUuid,
                dto.CreatedAt,
                dto.UpdatedAtUtc,
                dto.UpdatedByMachine,
                dto.MachineName,
                requesterId,
                dto.RelatedClasses,
                dto.Title,
                dto.FileType,
                dto.OriginalFilePath,
                dto.Pages,
                dto.PageRange,
                dto.Copies,
                dto.Sheets,
                a3,
                a4Reg,
                a4Cov,
                dto.PrinterName,
                dto.OriginalPaper,
                dto.Paper,
                dto.Duplex,
                dto.Color,
                dto.LayoutMode,
                dto.Staple,
                dto.CoverMode,
                dto.CoverTrayCode,
                dto.CoverDuplex,
                dto.Tray,
                dto.MediaType,
                dto.Orientation,
                dto.UnitPrice,
                dto.Amount,
                dto.AmountOverride,
                dto.IsFree,
                dto.OverrideReason,
                dto.SavedPath,
                dto.PdfPath,
                dto.Status,
                dto.PaidStatus,
                dto.PaidAt,
                dto.Note
            }, tx);
            return;
        }

        if (IsNewerOrEqual(dto.UpdatedAtUtc, existing.UpdatedAt))
        {
            conn.Execute("""
                UPDATE print_jobs
                SET updated_at = @UpdatedAtUtc,
                    updated_by_machine = @UpdatedByMachine,
                    requester_id = COALESCE(@requesterId, requester_id),
                    sheets_a3 = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN @a3 ELSE sheets_a3 END,
                    sheets_a4_regular = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN @a4Reg ELSE sheets_a4_regular END,
                    sheets_a4_cover = CASE WHEN sheets_a3 = 0 AND sheets_a4_regular = 0 AND sheets_a4_cover = 0 THEN @a4Cov ELSE sheets_a4_cover END,
                    status = @Status,
                    paid_status = @PaidStatus,
                    paid_at = @PaidAt,
                    note = COALESCE(@Note, note)
                WHERE id = @Id;
                """, new
            {
                dto.UpdatedAtUtc,
                dto.UpdatedByMachine,
                requesterId,
                a3,
                a4Reg,
                a4Cov,
                dto.Status,
                dto.PaidStatus,
                dto.PaidAt,
                dto.Note,
                existing.Id
            }, tx);
        }
    }

    private static void ApplyJobPaymentStatus(SqliteConnection conn, SqliteTransaction tx, JobPaymentSyncDto dto)
    {
        var existing = conn.QueryFirstOrDefault<PrintJob>(
            "SELECT * FROM print_jobs WHERE sync_uuid = @JobSyncUuid LIMIT 1;",
            new { dto.JobSyncUuid }, tx);

        if (existing == null)
            return;

        if (IsNewerOrEqual(dto.UpdatedAtUtc, existing.UpdatedAt))
        {
            conn.Execute("""
                UPDATE print_jobs
                SET status = @Status,
                    paid_status = @PaidStatus,
                    paid_at = @PaidAt,
                    updated_at = @UpdatedAtUtc,
                    updated_by_machine = @UpdatedByMachine
                WHERE id = @Id;
                """, new
            {
                dto.Status,
                dto.PaidStatus,
                dto.PaidAt,
                dto.UpdatedAtUtc,
                dto.UpdatedByMachine,
                existing.Id
            }, tx);
        }
    }

    private static bool IsNewerOrEqual(string? incomingUtc, string? existingUtc)
    {
        if (string.IsNullOrWhiteSpace(existingUtc))
            return true;
        if (!DateTimeOffset.TryParse(incomingUtc, out var incoming))
            return false;
        if (!DateTimeOffset.TryParse(existingUtc, out var existing))
            return true;
        return incoming >= existing;
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _repo.LocalEventGenerated -= OnLocalEventGenerated;
        StopWatching();
    }
}
