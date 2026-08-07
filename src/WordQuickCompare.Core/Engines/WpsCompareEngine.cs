using Microsoft.Win32;
using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Infrastructure;
using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Engines;

public sealed class WpsCompareEngine : ICompareEngine
{
    public static IReadOnlyList<string> ProgIdCandidates { get; } = new[]
    {
        "KWPS.Application",
        "WPS.Application",
        "wps.Application",
        "Kingsoft.Writer.Application"
    };

    private readonly OfficeStaRunner _staRunner;
    private readonly ILogService _log;

    public WpsCompareEngine(OfficeStaRunner staRunner, ILogService log)
    {
        _staRunner = staRunner;
        _log = log;
    }

    public string Name => "WPS文字";
    public CompareEngineKind Kind => CompareEngineKind.Wps;

    public bool IsAvailable() => FindAvailableProgId() is not null;

    public Task<CompareResult> CompareAsync(CompareRequest request, CancellationToken cancellationToken = default) =>
        _staRunner.RunAsync(() => CompareCore(request), cancellationToken);

    private CompareResult CompareCore(CompareRequest request)
    {
        object? application = null;
        object? documents = null;
        object? original = null;
        object? revised = null;
        object? result = null;
        var handedToUser = false;
        var applicationStarted = false;
        var progId = FindAvailableProgId();

        if (progId is null)
        {
            return CompareResult.Failed(Name, "未检测到WPS文字。", CompareFailureKind.EngineUnavailable);
        }

        try
        {
            var applicationType = Type.GetTypeFromProgID(progId, throwOnError: false);
            if (applicationType is null)
            {
                return CompareResult.Failed(Name, "未检测到可用的WPS文字自动化接口。", CompareFailureKind.EngineUnavailable);
            }

            try
            {
                application = Activator.CreateInstance(applicationType);
                applicationStarted = application is not null;
            }
            catch (Exception exception)
            {
                _log.Error($"创建独立WPS COM实例失败；ProgID={progId}。", exception);
                return CompareResult.Failed(
                    Name,
                    "无法启动WPS文字自动化实例。",
                    CompareFailureKind.AutomationStartup,
                    exception.HResult);
            }

            if (application is null)
            {
                return CompareResult.Failed(Name, "无法启动WPS文字自动化实例。", CompareFailureKind.AutomationStartup);
            }

            ComInterop.TrySetProperty(application, "Visible", false);
            ComInterop.TrySetProperty(application, "DisplayAlerts", 0);
            ComInterop.TrySetProperty(application, "AutomationSecurity", 3);

            documents = ComInterop.GetProperty(application, "Documents")
                ?? throw new InvalidOperationException("WPS未提供Documents对象。");
            original = OfficeAutomationSupport.OpenReadOnly(documents, request.OriginalFilePath, allowCompatibilityFallback: true);
            revised = OfficeAutomationSupport.OpenReadOnly(documents, request.RevisedFilePath, allowCompatibilityFallback: true);

            try
            {
                result = InvokeCompareWithFallback(application, original, revised, request);
            }
            catch (Exception exception) when (ComInterop.IsSignatureMismatch(exception))
            {
                _log.Error($"WPS未暴露兼容的CompareDocuments签名；ProgID={progId}。", exception);
                return CompareResult.Failed(
                    Name,
                    "当前安装的WPS版本未提供可调用的文档比较接口。",
                    CompareFailureKind.Unsupported,
                    exception.HResult);
            }

            if (result is null)
            {
                return CompareResult.Failed(
                    Name,
                    "当前安装的WPS版本未提供可调用的文档比较接口。",
                    CompareFailureKind.Unsupported);
            }

            OfficeAutomationSupport.SaveAsDocx(result, request.OutputFilePath, allowCompatibilityFallback: true);
            ComInterop.SafeCloseDocument(ref revised);
            ComInterop.SafeCloseDocument(ref original);
            ComInterop.FinalRelease(ref documents);

            if (request.AutoOpenResult)
            {
                ComInterop.TrySetProperty(application, "Visible", true);
                ComInterop.Retry(() => ComInterop.Invoke(result, "Activate"));
                handedToUser = true;
            }
            else
            {
                ComInterop.SafeCloseDocument(ref result);
            }

            _log.Info($"比较完成；引擎={Name}；ProgID={progId}；结果已保存");
            return CompareResult.Succeeded(Name, request.OutputFilePath);
        }
        catch (Exception exception)
        {
            _log.Error($"WPS比较失败；ProgID={progId}。", exception);
            return OfficeAutomationSupport.CreateFailure(Name, exception);
        }
        finally
        {
            ComInterop.SafeCloseDocument(ref revised);
            ComInterop.SafeCloseDocument(ref original);
            ComInterop.FinalRelease(ref documents);

            if (!handedToUser)
            {
                ComInterop.SafeCloseDocument(ref result);
                if (applicationStarted)
                {
                    ComInterop.SafeQuit(ref application);
                }
            }
            else
            {
                ComInterop.FinalRelease(ref result);
            }

            ComInterop.FinalRelease(ref application);
        }
    }

    private static object? InvokeCompareWithFallback(
        object application,
        object original,
        object revised,
        CompareRequest request)
    {
        var granularity = OfficeAutomationSupport.GranularityValue(request.CompareGranularity);
        var attempts = new Func<object?>[]
        {
            () => ComInterop.Invoke(
                application,
                "CompareDocuments",
                original,
                revised,
                2,
                granularity,
                request.CompareFormatting,
                request.CompareCaseChanges,
                request.CompareWhitespace,
                request.CompareTables,
                request.CompareHeaders,
                request.CompareFootnotes,
                request.CompareTextboxes,
                request.CompareFields,
                request.CompareComments,
                request.CompareMoves,
                "文档快比",
                true),
            () => ComInterop.Invoke(
                application,
                "CompareDocuments",
                original,
                revised,
                2,
                granularity,
                request.CompareFormatting,
                request.CompareCaseChanges,
                request.CompareWhitespace,
                request.CompareTables,
                request.CompareHeaders,
                request.CompareFootnotes,
                request.CompareTextboxes,
                request.CompareFields,
                request.CompareComments,
                request.CompareMoves),
            () => ComInterop.Invoke(application, "CompareDocuments", original, revised, 2, granularity),
            () => ComInterop.Invoke(application, "CompareDocuments", original, revised)
        };

        Exception? lastSignatureException = null;
        foreach (var attempt in attempts)
        {
            try
            {
                return ComInterop.Retry(attempt);
            }
            catch (Exception exception) when (ComInterop.IsSignatureMismatch(exception))
            {
                lastSignatureException = exception;
            }
        }

        throw lastSignatureException ?? new MissingMethodException("CompareDocuments");
    }

    private static string? FindAvailableProgId()
    {
        foreach (var progId in ProgIdCandidates)
        {
            try
            {
                if (Type.GetTypeFromProgID(progId, throwOnError: false) is not null)
                {
                    return progId;
                }

                using var clsidKey = Registry.ClassesRoot.OpenSubKey($"{progId}\\CLSID", writable: false);
                if (clsidKey?.GetValue(null) is string clsid && !string.IsNullOrWhiteSpace(clsid))
                {
                    return progId;
                }
            }
            catch
            {
                // Some WPS installations expose only part of their registration.
            }
        }

        return null;
    }
}
