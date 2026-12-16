using QuanLyInAn.Core.Data;
using QuanLyInAn.Core.Helpers;

namespace QuanLyInAn.Core.Services;

public sealed class StorageService
{
    private readonly Repository _repo;

    public StorageService(Repository repo)
    {
        _repo = repo;
    }

    public string GetStorageBaseDir()
    {
        string baseDir = _repo.GetSetting("storage_dir", @"D:\DeDaIn");
        try
        {
            string? root = Path.GetPathRoot(baseDir);
            if (!string.IsNullOrEmpty(root) && !Directory.Exists(root))
            {
                string docs = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
                baseDir = !string.IsNullOrEmpty(docs)
                    ? Path.Combine(docs, "DeDaIn")
                    : Path.Combine(DatabaseService.GetAppDataDir(), "DeDaIn");
            }

            Directory.CreateDirectory(baseDir);
            return baseDir;
        }
        catch
        {
            string fallback = Path.Combine(DatabaseService.GetAppDataDir(), "DeDaIn");
            Directory.CreateDirectory(fallback);
            return fallback;
        }
    }

    public (string SavedOriginalPath, string SavedPdfPath) OrganizeAndSaveFiles(
        string originalFilePath,
        string? convertedPdfPath,
        string requesterType,
        string requesterName,
        int copies = 1,
        string? title = null)
    {
        string baseDir = GetStorageBaseDir();
        bool unaccent = _repo.GetSetting("unaccent_folder_name", "0") == "1";
        bool savePdf = _repo.GetSetting("save_converted_pdf", "1") == "1";

        string typeFolder = requesterType switch
        {
            "teacher" => "GiaoVien",
            "class" => "Lop",
            _ => "Khac"
        };

        string cleanReqName = TextHelper.SanitizeFilename(
            string.IsNullOrWhiteSpace(requesterName) ? "Chung" : requesterName,
            unaccent,
            50);

        DateTime now = DateTime.Now;
        string dateStr = now.ToString("yyyy-MM-dd");
        string timePrefix = now.ToString("HHmm");

        string targetDir = Path.Combine(baseDir, typeFolder, cleanReqName, dateStr);
        Directory.CreateDirectory(targetDir);

        string fileTitle = !string.IsNullOrWhiteSpace(title)
            ? title
            : Path.GetFileNameWithoutExtension(originalFilePath);
        string cleanTitle = TextHelper.SanitizeFilename(fileTitle, unaccent, 60);
        string origExt = Path.GetExtension(originalFilePath).ToLowerInvariant();
        string baseFileName = $"{timePrefix}_{cleanTitle}_{copies}ban";

        string targetOrig = Path.Combine(targetDir, $"{baseFileName}{origExt}");
        int counter = 2;
        while (File.Exists(targetOrig))
        {
            targetOrig = Path.Combine(targetDir, $"{baseFileName}_{counter}{origExt}");
            counter++;
        }

        try
        {
            if (File.Exists(originalFilePath))
                File.Copy(originalFilePath, targetOrig, overwrite: false);
            else
                targetOrig = originalFilePath;
        }
        catch
        {
            targetOrig = originalFilePath;
        }

        string targetPdf = string.Empty;
        if (savePdf && !string.IsNullOrEmpty(convertedPdfPath) && File.Exists(convertedPdfPath))
        {
            targetPdf = Path.ChangeExtension(targetOrig, ".pdf");
            try
            {
                if (!string.Equals(Path.GetFullPath(convertedPdfPath), Path.GetFullPath(targetPdf), StringComparison.OrdinalIgnoreCase))
                    File.Copy(convertedPdfPath, targetPdf, overwrite: true);
            }
            catch
            {
                targetPdf = convertedPdfPath;
            }
        }

        return (targetOrig, targetPdf);
    }
}
