using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Models;

namespace QuanLyInAn.Tests;

public class PresetPersistenceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly DatabaseService _db;
    private readonly Repository _repo;

    public PresetPersistenceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"qlia_presets_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
        _db = new DatabaseService(Path.Combine(_tempDir, "test.db"));
        _db.Initialize();
        _repo = new Repository(_db);
    }

    [Fact]
    public void Presets_Add_Delete_And_Persist_Across_Reinitialize()
    {
        // 1. Initial seeding creates 8 default presets
        var initial = _repo.GetPresets();
        Assert.Equal(8, initial.Count);

        // 2. Deleting a default preset persists across re-calling Initialize()
        var first = initial[0];
        Assert.True(_repo.DeletePreset(first.Id));
        _db.Initialize();

        var afterDelete = _repo.GetPresets();
        Assert.Equal(7, afterDelete.Count);
        Assert.DoesNotContain(afterDelete, p => p.Name == first.Name);

        // 3. Adding a custom preset, retrieving by ID, and deleting works
        long newId = _repo.CreatePreset(new Preset
        {
            Name = "Mẫu Test C# A3 Màu",
            OriginalPaper = "auto",
            Paper = "A3",
            FitToPaper = 1,
            Duplex = 0,
            Color = 1,
            LayoutMode = "standard",
            Copies = 2
        });
        var loaded = _repo.GetPresetById(newId);
        Assert.NotNull(loaded);
        Assert.Equal("A3", loaded!.Paper);
        Assert.Equal(1, loaded.Color);

        Assert.True(_repo.DeletePreset(newId));
        Assert.Null(_repo.GetPresetById(newId));

        // 4. Deleting ALL presets stays empty even after Initialize()
        foreach (var p in _repo.GetPresets())
            Assert.True(_repo.DeletePreset(p.Id));

        Assert.Empty(_repo.GetPresets());
        _db.Initialize();
        Assert.Empty(_repo.GetPresets());
    }

    public void Dispose()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }
}
