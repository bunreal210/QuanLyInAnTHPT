using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace QuanLyInAn.Core.Helpers;

public static partial class TextHelper
{
    [GeneratedRegex(@"[\\/*?:""<>|]")]
    private static partial Regex InvalidFilenameCharsRegex();

    public static string RemoveAccents(string? input)
    {
        if (string.IsNullOrWhiteSpace(input))
            return string.Empty;

        string normalized = input.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        foreach (char c in normalized)
        {
            var category = CharUnicodeInfo.GetUnicodeCategory(c);
            if (category != UnicodeCategory.NonSpacingMark)
            {
                sb.Append(c);
            }
        }

        return sb.ToString()
            .Normalize(NormalizationForm.FormC)
            .Replace('đ', 'd')
            .Replace('Đ', 'D')
            .ToLowerInvariant()
            .Trim();
    }

    public static string NormalizePaperName(string? paper)
    {
        if (string.IsNullOrWhiteSpace(paper))
            return "A4";

        string upper = paper.Trim().ToUpperInvariant();
        string[] standards = ["A3", "A4", "A5", "B4", "B5", "LETTER", "LEGAL"];
        foreach (string std in standards)
        {
            if (upper == std || Regex.IsMatch(upper, $@"\b{std}\b"))
            {
                return std switch
                {
                    "LETTER" => "Letter",
                    "LEGAL" => "Legal",
                    _ => std
                };
            }
        }

        if (upper.Contains("11") && upper.Contains("17"))
            return "A3";

        return paper.Trim();
    }

    public static string SanitizeFilename(string? filename, bool unaccent = false, int maxLen = 80)
    {
        if (string.IsNullOrWhiteSpace(filename))
            return "TaiLieu";

        string clean = InvalidFilenameCharsRegex().Replace(filename, "_").Trim();
        if (unaccent)
        {
            string normalized = clean.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(normalized.Length);
            foreach (char c in normalized)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                    sb.Append(c);
            }
            clean = sb.ToString().Normalize(NormalizationForm.FormC).Replace('đ', 'd').Replace('Đ', 'D');
        }

        string ext = Path.GetExtension(clean);
        string name = Path.GetFileNameWithoutExtension(clean);
        if (name.Length > maxLen)
            name = name[..maxLen];

        return $"{name}{ext}";
    }
}
