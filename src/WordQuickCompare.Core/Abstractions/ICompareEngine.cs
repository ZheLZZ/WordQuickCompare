using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Abstractions;

public interface ICompareEngine
{
    string Name { get; }
    CompareEngineKind Kind { get; }
    bool IsAvailable();
    Task<CompareResult> CompareAsync(CompareRequest request, CancellationToken cancellationToken = default);
}

public interface ISettingsService
{
    string SettingsFilePath { get; }
    AppSettings Load();
    void Save(AppSettings settings);
}

public interface ILogService
{
    string LogDirectory { get; }
    void Info(string message);
    void Error(string message, Exception exception);
}
