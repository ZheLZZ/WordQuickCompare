using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Infrastructure;
using WordQuickCompare.Core.Models;
using System.Runtime.InteropServices;

namespace WordQuickCompare.Core.Engines;

public sealed class MicrosoftWordCompareEngine : ICompareEngine
{
    private const string ProgId = "Word.Application";
    private readonly OfficeStaRunner _staRunner;
    private readonly ILogService _log;

    public MicrosoftWordCompareEngine(OfficeStaRunner staRunner, ILogService log)
    {
        _staRunner = staRunner;
        _log = log;
    }

    public string Name => "Microsoft Word";
    public CompareEngineKind Kind => CompareEngineKind.MicrosoftWord;

    public bool IsAvailable()
    {
        try
        {
            return Type.GetTypeFromProgID(ProgId, throwOnError: false) is not null;
        }
        catch
        {
            return false;
        }
    }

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

        try
        {
            _log.Info($"Word比较阶段=准备创建COM实例；进程架构={RuntimeInformation.ProcessArchitecture}");
            var applicationType = Type.GetTypeFromProgID(ProgId, throwOnError: false);
            if (applicationType is null)
            {
                return CompareResult.Failed(Name, "未检测到Microsoft Word。", CompareFailureKind.EngineUnavailable);
            }

            try
            {
                application = Activator.CreateInstance(applicationType);
                applicationStarted = application is not null;
                _log.Info("Word比较阶段=COM实例创建完成");
            }
            catch (Exception exception)
            {
                _log.Error("创建独立Word COM实例失败。", exception);
                return CompareResult.Failed(
                    Name,
                    CreateAutomationStartupMessage(exception),
                    CompareFailureKind.AutomationStartup,
                    exception.HResult);
            }

            if (application is null)
            {
                return CompareResult.Failed(Name, "无法启动Microsoft Word自动化实例。", CompareFailureKind.AutomationStartup);
            }

            ComInterop.TrySetProperty(application, "Visible", false);
            ComInterop.TrySetProperty(application, "DisplayAlerts", 0);
            ComInterop.TrySetProperty(application, "AutomationSecurity", 3);

            documents = ComInterop.GetProperty(application, "Documents")
                ?? throw new InvalidOperationException("Word未提供Documents对象。");
            _log.Info("Word比较阶段=打开旧版本文档");
            original = OfficeAutomationSupport.OpenReadOnly(documents, request.OriginalFilePath, allowCompatibilityFallback: false);
            _log.Info("Word比较阶段=打开新版本文档");
            revised = OfficeAutomationSupport.OpenReadOnly(documents, request.RevisedFilePath, allowCompatibilityFallback: false);

            _log.Info("Word比较阶段=调用CompareDocuments");
            result = ComInterop.Retry(() =>
            {
                dynamic word = application;
                return (object)word.CompareDocuments(
                    original,
                    revised,
                    2,
                    OfficeAutomationSupport.GranularityValue(request.CompareGranularity),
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
                    true);
            });

            _log.Info("Word比较阶段=保存对比结果");
            OfficeAutomationSupport.SaveAsDocx(result, request.OutputFilePath, allowCompatibilityFallback: false);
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

            _log.Info($"比较完成；引擎={Name}；结果已保存");
            return CompareResult.Succeeded(Name, request.OutputFilePath);
        }
        catch (Exception exception)
        {
            _log.Error("Microsoft Word比较失败。", exception);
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

    private static string CreateAutomationStartupMessage(Exception exception) =>
        exception.HResult is unchecked((int)0x80080005) or unchecked((int)0x80070520)
            ? "Microsoft Word自动化服务启动失败。如果原生x64版持续失败，请改用Office兼容版（win-x86）；它同样可在Windows 11 x64上运行并调用本机Word。"
            : "无法启动Microsoft Word自动化实例。";
}
