using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;
using QuanLyInAn.Core.Services;

namespace QuanLyInAn.Tests;

public class DeltaSyncServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly string _cloudDir;

    public DeltaSyncServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_sync_{Guid.NewGuid():N}");
        _cloudDir = Path.Combine(_tempDir, "CloudDrive");
        Directory.CreateDirectory(_cloudDir);
    }

    [Fact]
    public void TwoMachines_SyncJobs_And_RemotePaymentUpdate_Idempotently()
    {
        // Setup PC-A
        var dbA = new DatabaseService(Path.Combine(_tempDir, "pc_a.db"));
        dbA.Initialize();
        var repoA = new Repository(dbA);
        using var syncA = new DeltaSyncService(dbA, repoA);
        syncA.SetCloudFolder(_cloudDir);

        // Setup PC-B
        var dbB = new DatabaseService(Path.Combine(_tempDir, "pc_b.db"));
        dbB.Initialize();
        var repoB = new Repository(dbB);
        using var syncB = new DeltaSyncService(dbB, repoB);
        syncB.SetCloudFolder(_cloudDir);

        // 1. PC-A creates a new teacher and prints a job
        var teacherA = repoA.UpsertRequester(new Requester
        {
            Name = "Cô Trần Thị B",
            Type = "teacher",
            Department = "Hóa học"
        });

        var jobA = repoA.InsertPrintJob(new PrintJob
        {
            MachineName = "PC-PHONG-IN",
            RequesterId = teacherA.Id,
            Title = "Đề kiểm tra Hóa 12",
            FileType = "docx",
            Pages = 4,
            Copies = 45,
            Sheets = 90,
            UnitPrice = 350,
            Amount = 31500,
            Status = "printed",
            PaidStatus = "unpaid"
        });

        // 2. PC-B syncs from cloud folder and receives both requester and job
        var (okB, appliedB, _) = syncB.SyncNow(_cloudDir);
        Assert.True(okB);
        Assert.True(appliedB >= 2);

        var jobsOnB = repoB.GetPrintJobs();
        var syncedJobOnB = Assert.Single(jobsOnB, j => j.SyncUuid == jobA.SyncUuid);
        Assert.Equal("Cô Trần Thị B", syncedJobOnB.RequesterName);
        Assert.Equal("unpaid", syncedJobOnB.PaidStatus);
        Assert.Equal(31500, syncedJobOnB.Amount);

        // 3. Wait slightly so LWW timestamp on PC-B is strictly newer, then PC-B marks job PAID
        Thread.Sleep(20);
        repoB.MarkJobsPaid(jobIds: [syncedJobOnB.Id]);

        // 4. PC-A syncs and sees the job is now PAID!
        var (okA, appliedA, _) = syncA.SyncNow(_cloudDir);
        Assert.True(okA);
        Assert.True(appliedA >= 1);

        var jobsOnA = repoA.GetPrintJobs();
        var updatedJobOnA = Assert.Single(jobsOnA, j => j.SyncUuid == jobA.SyncUuid);
        Assert.Equal("paid", updatedJobOnA.PaidStatus);
        Assert.False(string.IsNullOrWhiteSpace(updatedJobOnA.PaidAt));

        // 5. Re-running SyncNow on PC-A or PC-B must be idempotent (0 new applied)
        var (_, secondSyncA, _) = syncA.SyncNow(_cloudDir);
        var (_, secondSyncB, _) = syncB.SyncNow(_cloudDir);
        Assert.Equal(0, secondSyncA);
        Assert.Equal(0, secondSyncB);
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
