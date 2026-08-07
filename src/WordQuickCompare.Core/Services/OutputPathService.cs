using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Services;

public sealed class OutputPathService
{
    private readonly Func<string, bool> _canWriteDirectory;
    private readonly Func<string, bool> _fileExists;
    private readonly string _fallbackRoot;

    public OutputPathService(
        Func<string, bool>? canWriteDirectory = null,
        Func<string, bool>? fileExists = null,
        string? fallbackRoot = null)
    {
        _canWriteDirectory = canWriteDirectory ?? CanWriteDirectory;
        _fileExists = fileExists ?? File.Exists;
        _fallbackRoot = fallbackRoot ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "文档快比");
    }

    public OutputPathResult CreateOutputPath(string revisedFilePath, DateTime? timestamp = null)
    {
        var revisedFullPath = Path.GetFullPath(revisedFilePath);
        var preferredDirectory = Path.GetDirectoryName(revisedFullPath)
            ?? throw new ArgumentException("新版本文档没有有效的目录。", nameof(revisedFilePath));

        var usedFallback = !_canWriteDirectory(preferredDirectory);
        var outputDirectory = usedFallback ? _fallbackRoot : preferredDirectory;
        Directory.CreateDirectory(outputDirectory);

        if (!_canWriteDirectory(outputDirectory))
        {
            throw new UnauthorizedAccessException("无法写入新版本所在目录或用户文档备用目录。");
        }

        var baseName = SanitizeFileName(Path.GetFileNameWithoutExtension(revisedFullPath));
        var stamp = (timestamp ?? DateTime.Now).ToString("yyyyMMdd_HHmmss");
        var firstName = $"{baseName}_对比结果_{stamp}.docx";
        var candidate = Path.Combine(outputDirectory, firstName);

        var sequence = 2;
        while (_fileExists(candidate))
        {
            candidate = Path.Combine(outputDirectory, $"{baseName}_对比结果_{stamp}_{sequence}.docx");
            sequence++;
        }

        return new OutputPathResult(
            candidate,
            usedFallback,
            usedFallback ? "新版本所在目录不可写，结果将保存到用户文档中的“文档快比”目录。" : null);
    }

    public static string SanitizeFileName(string fileName)
    {
        var invalidCharacters = Path.GetInvalidFileNameChars();
        var sanitized = new string(fileName.Select(c => invalidCharacters.Contains(c) ? '_' : c).ToArray()).Trim();
        return string.IsNullOrWhiteSpace(sanitized) ? "文档" : sanitized;
    }

    private static bool CanWriteDirectory(string directory)
    {
        try
        {
            Directory.CreateDirectory(directory);
            var probe = Path.Combine(directory, $".wordquickcompare_{Guid.NewGuid():N}.tmp");
            using (new FileStream(probe, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose))
            {
            }

            if (File.Exists(probe))
            {
                File.Delete(probe);
            }

            return true;
        }
        catch
        {
            return false;
        }
    }
}
