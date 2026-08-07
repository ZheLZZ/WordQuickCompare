using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Models;

namespace WordQuickCompare.Core.Services;

public sealed class CompareEngineDetector
{
    private readonly IReadOnlyDictionary<CompareEngineKind, ICompareEngine> _engines;

    public CompareEngineDetector(IEnumerable<ICompareEngine> engines)
    {
        _engines = engines.ToDictionary(engine => engine.Kind);
    }

    public IReadOnlyList<EngineAvailability> Detect() =>
        new[] { CompareEngineKind.Wps, CompareEngineKind.MicrosoftWord }
            .Select(kind =>
            {
                if (!_engines.TryGetValue(kind, out var engine))
                {
                    return new EngineAvailability(kind, DisplayName(kind), false, "引擎未配置");
                }

                try
                {
                    return new EngineAvailability(kind, engine.Name, engine.IsAvailable());
                }
                catch (Exception exception)
                {
                    return new EngineAvailability(kind, engine.Name, false, exception.Message);
                }
            })
            .ToList();

    public ICompareEngine? GetEngine(CompareEngineKind kind) =>
        _engines.GetValueOrDefault(kind);

    private static string DisplayName(CompareEngineKind kind) => kind switch
    {
        CompareEngineKind.Wps => "WPS文字",
        CompareEngineKind.MicrosoftWord => "Microsoft Word",
        _ => "自动选择"
    };
}

