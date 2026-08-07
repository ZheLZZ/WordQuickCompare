namespace WordQuickCompare.Core.Models;

public enum CompareEngineKind
{
    Auto,
    Wps,
    MicrosoftWord
}

public enum CompareGranularity
{
    Character,
    Word
}

public enum CompareFailureKind
{
    None,
    EngineUnavailable,
    Unsupported,
    AutomationStartup,
    OfficeBusy,
    InvalidDocument,
    AccessDenied,
    SaveFailed,
    Unknown
}

public sealed record CompareRequest
{
    public required string OriginalFilePath { get; init; }
    public required string RevisedFilePath { get; init; }
    public required string OutputFilePath { get; init; }
    public CompareGranularity CompareGranularity { get; init; } = CompareGranularity.Character;
    public bool CompareFormatting { get; init; } = true;
    public bool CompareComments { get; init; } = true;
    public bool CompareHeaders { get; init; } = true;
    public bool CompareFootnotes { get; init; } = true;
    public bool CompareTextboxes { get; init; } = true;
    public bool CompareFields { get; init; } = true;
    public bool CompareTables { get; init; } = true;
    public bool CompareWhitespace { get; init; } = true;
    public bool CompareCaseChanges { get; init; } = true;
    public bool CompareMoves { get; init; } = true;
    public bool AutoOpenResult { get; init; } = true;
}

public sealed record CompareResult
{
    public bool Success { get; init; }
    public required string EngineName { get; init; }
    public string? OutputFilePath { get; init; }
    public string? ErrorMessage { get; init; }
    public CompareFailureKind FailureKind { get; init; }
    public int? ComErrorCode { get; init; }

    public static CompareResult Succeeded(string engineName, string outputFilePath) => new()
    {
        Success = true,
        EngineName = engineName,
        OutputFilePath = outputFilePath
    };

    public static CompareResult Failed(
        string engineName,
        string message,
        CompareFailureKind kind = CompareFailureKind.Unknown,
        int? comErrorCode = null) => new()
    {
        Success = false,
        EngineName = engineName,
        ErrorMessage = message,
        FailureKind = kind,
        ComErrorCode = comErrorCode
    };
}

public sealed record ValidationResult(bool IsValid, string? ErrorMessage)
{
    public static ValidationResult Valid() => new(true, null);
    public static ValidationResult Invalid(string message) => new(false, message);
}

public sealed record EngineAvailability(
    CompareEngineKind Kind,
    string Name,
    bool IsAvailable,
    string? Detail = null);

public sealed record CommandLineParseResult(
    IReadOnlyList<string> ValidFiles,
    string? Warning);

public sealed record OutputPathResult(
    string Path,
    bool UsedFallback,
    string? Warning = null);

public sealed record AppSettings
{
    public CompareEngineKind SelectedEngine { get; init; } = CompareEngineKind.Auto;
    public CompareEngineKind? LastSuccessfulEngine { get; init; }
    public CompareGranularity Granularity { get; init; } = CompareGranularity.Character;
    public bool CompareFormatting { get; init; } = true;
    public bool CompareComments { get; init; } = true;
    public bool CompareHeaders { get; init; } = true;
    public bool CompareFootnotes { get; init; } = true;
    public bool CompareTextboxes { get; init; } = true;
    public bool CompareFields { get; init; } = true;
    public bool CompareTables { get; init; } = true;
    public bool CompareWhitespace { get; init; } = true;
    public bool CompareCaseChanges { get; init; } = true;
    public bool CompareMoves { get; init; } = true;
    public bool AutoOpenResult { get; init; } = true;
    public WindowPlacement Window { get; init; } = new();
}

public sealed record WindowPlacement
{
    public double Width { get; init; } = 1060;
    public double Height { get; init; } = 760;
    public double? Left { get; init; }
    public double? Top { get; init; }
    public bool IsMaximized { get; init; }
}
