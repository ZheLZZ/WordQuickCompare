using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Services;

public sealed class CompareCoordinator
{
    private readonly CompareEngineDetector _detector;
    private readonly ILogService _log;

    public CompareCoordinator(CompareEngineDetector detector, ILogService log)
    {
        _detector = detector;
        _log = log;
    }

    public async Task<CompareResult> CompareAsync(
        CompareRequest request,
        CompareEngineKind selectedEngine,
        CompareEngineKind? lastSuccessfulEngine,
        CancellationToken cancellationToken = default)
    {
        if (selectedEngine != CompareEngineKind.Auto)
        {
            var selected = _detector.GetEngine(selectedEngine);
            if (selected is null || !SafeIsAvailable(selected))
            {
                return CompareResult.Failed(
                    selected?.Name ?? DisplayName(selectedEngine),
                    $"未检测到{DisplayName(selectedEngine)}。",
                    CompareFailureKind.EngineUnavailable);
            }

            _log.Info($"开始比较；引擎={selected.Name}；选择模式=手动");
            return await selected.CompareAsync(request, cancellationToken).ConfigureAwait(false);
        }

        var order = BuildAutomaticOrder(lastSuccessfulEngine);
        CompareResult? lastFailure = null;
        foreach (var kind in order)
        {
            var engine = _detector.GetEngine(kind);
            if (engine is null || !SafeIsAvailable(engine))
            {
                continue;
            }

            _log.Info($"开始比较；引擎={engine.Name}；选择模式=自动");
            var result = await engine.CompareAsync(request, cancellationToken).ConfigureAwait(false);
            if (result.Success)
            {
                return result;
            }

            lastFailure = result;
            if (result.FailureKind is not (
                CompareFailureKind.EngineUnavailable or
                CompareFailureKind.Unsupported or
                CompareFailureKind.AutomationStartup))
            {
                return result;
            }

            _log.Info($"自动模式下{engine.Name}不可用或不支持比较，尝试下一引擎。");
        }

        return lastFailure ?? CompareResult.Failed(
            "自动选择",
            "未检测到WPS或Microsoft Word。",
            CompareFailureKind.EngineUnavailable);
    }

    public static IReadOnlyList<CompareEngineKind> BuildAutomaticOrder(CompareEngineKind? lastSuccessfulEngine)
    {
        var order = new List<CompareEngineKind>();
        if (lastSuccessfulEngine is CompareEngineKind.Wps or CompareEngineKind.MicrosoftWord)
        {
            order.Add(lastSuccessfulEngine.Value);
        }

        if (!order.Contains(CompareEngineKind.Wps))
        {
            order.Add(CompareEngineKind.Wps);
        }

        if (!order.Contains(CompareEngineKind.MicrosoftWord))
        {
            order.Add(CompareEngineKind.MicrosoftWord);
        }

        return order;
    }

    private static bool SafeIsAvailable(ICompareEngine engine)
    {
        try
        {
            return engine.IsAvailable();
        }
        catch
        {
            return false;
        }
    }

    private static string DisplayName(CompareEngineKind kind) => kind switch
    {
        CompareEngineKind.Wps => "WPS文字",
        CompareEngineKind.MicrosoftWord => "Microsoft Word",
        _ => "WPS或Microsoft Word"
    };
}
