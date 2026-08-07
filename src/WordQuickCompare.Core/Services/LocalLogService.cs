using System.Runtime.InteropServices;
using System.Text;
using WordQuickCompare.Core.Abstractions;

namespace WordQuickCompare.Core.Services;

public sealed class LocalLogService : ILogService
{
    private readonly object _sync = new();
    private readonly string _logFilePath;

    public LocalLogService(string? logDirectory = null)
    {
        LogDirectory = logDirectory ?? Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "WordQuickCompare",
            "Logs");
        _logFilePath = Path.Combine(LogDirectory, $"WordQuickCompare_{DateTime.Now:yyyyMMdd}.log");
    }

    public string LogDirectory { get; }

    public void Info(string message) => Write("INFO", message);

    public void Error(string message, Exception exception)
    {
        var builder = new StringBuilder(message)
            .Append(" | ").Append(exception.GetType().FullName)
            .Append(" | ").Append(exception.Message);
        if (exception is COMException comException)
        {
            builder.Append(" | HRESULT=0x").Append(comException.HResult.ToString("X8"));
        }

        builder.AppendLine().Append(exception.StackTrace);
        Write("ERROR", builder.ToString());
    }

    private void Write(string level, string message)
    {
        try
        {
            lock (_sync)
            {
                Directory.CreateDirectory(LogDirectory);
                File.AppendAllText(
                    _logFilePath,
                    $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} [{level}] {message}{Environment.NewLine}",
                    Encoding.UTF8);
            }
        }
        catch
        {
            // Logging is deliberately non-fatal.
        }
    }
}

