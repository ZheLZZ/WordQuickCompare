using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Services;

public sealed class FileValidationService
{
    private static readonly HashSet<string> SupportedExtensions =
        new(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx" };

    public ValidationResult ValidateDocument(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            return ValidationResult.Invalid("请选择Word文档。");
        }

        try
        {
            var fullPath = Path.GetFullPath(path);
            if (!File.Exists(fullPath))
            {
                return ValidationResult.Invalid("文件不存在，请重新选择。");
            }

            if (!SupportedExtensions.Contains(Path.GetExtension(fullPath)))
            {
                return ValidationResult.Invalid("第一版仅支持 .docx 和 .doc 文件。");
            }

            if (new FileInfo(fullPath).Length == 0)
            {
                return ValidationResult.Invalid("文件大小为0字节，无法比较。");
            }

            return ValidationResult.Valid();
        }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return ValidationResult.Invalid("文件路径无效，请重新选择。");
        }
        catch (UnauthorizedAccessException)
        {
            return ValidationResult.Invalid("没有权限读取所选文件。");
        }
        catch (IOException)
        {
            return ValidationResult.Invalid("无法读取所选文件，请确认文件未损坏或被独占占用。");
        }
    }

    public ValidationResult ValidatePair(string? originalPath, string? revisedPath, string? outputPath = null)
    {
        var original = ValidateDocument(originalPath);
        if (!original.IsValid)
        {
            return ValidationResult.Invalid($"旧版本：{original.ErrorMessage}");
        }

        var revised = ValidateDocument(revisedPath);
        if (!revised.IsValid)
        {
            return ValidationResult.Invalid($"新版本：{revised.ErrorMessage}");
        }

        var originalFullPath = Path.GetFullPath(originalPath!);
        var revisedFullPath = Path.GetFullPath(revisedPath!);
        if (string.Equals(originalFullPath, revisedFullPath, StringComparison.OrdinalIgnoreCase))
        {
            return ValidationResult.Invalid("两个文档不能是同一个文件。");
        }

        if (!string.IsNullOrWhiteSpace(outputPath))
        {
            var outputFullPath = Path.GetFullPath(outputPath);
            if (string.Equals(outputFullPath, originalFullPath, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(outputFullPath, revisedFullPath, StringComparison.OrdinalIgnoreCase))
            {
                return ValidationResult.Invalid("输出路径不能覆盖任一源文件。");
            }
        }

        return ValidationResult.Valid();
    }
}

