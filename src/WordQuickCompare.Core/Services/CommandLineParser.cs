using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Services;

public sealed class CommandLineParser
{
    private readonly FileValidationService _validationService;

    public CommandLineParser(FileValidationService validationService)
    {
        _validationService = validationService;
    }

    public CommandLineParseResult Parse(IEnumerable<string> arguments)
    {
        var supplied = arguments.Where(argument => !string.IsNullOrWhiteSpace(argument)).ToList();
        var valid = supplied
            .Where(argument => _validationService.ValidateDocument(argument).IsValid)
            .Select(Path.GetFullPath)
            .Take(2)
            .ToList();

        var messages = new List<string>();
        if (supplied.Count > 2)
        {
            messages.Add("启动参数超过两个文件，仅处理前两个有效的Word文档。");
        }

        if (valid.Count < Math.Min(supplied.Count, 2))
        {
            messages.Add("部分启动参数不是有效的 .doc 或 .docx 文件，已忽略。");
        }

        return new CommandLineParseResult(valid, messages.Count == 0 ? null : string.Join(" ", messages));
    }
}

