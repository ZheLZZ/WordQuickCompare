using System.Runtime.InteropServices;
using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Engines;
using WordQuickCompare.Core.Infrastructure;
using WordQuickCompare.Core.Models;
using WordQuickCompare.Core.Services;

namespace WordQuickCompare.Tests;

internal static class Program
{
    private static readonly List<(string Name, Func<Task> Run)> Tests = new()
    {
        ("文件扩展名校验", FileExtensionValidation),
        ("相同文件判断", SameFileValidation),
        ("同时拖入两个文件按修改时间排序", PairOrderingByModificationTime),
        ("输出文件名生成", OutputFileNameGeneration),
        ("输出重名自动增加序号", OutputCollisionAddsSequence),
        ("不可写目录使用备用目录", OutputFallsBack),
        ("自动引擎选择顺序", AutomaticEngineOrder),
        ("手动指定引擎不自动切换", ManualEngineDoesNotFallback),
        ("命令行参数解析", CommandLineParsing),
        ("设置保存与读取", SettingsRoundTrip)
    };

    public static async Task<int> Main(string[] args)
    {
        if (args.Contains("--word-smoke", StringComparer.OrdinalIgnoreCase))
        {
            return await RunWordSmokeTest();
        }

        var failures = new List<string>();
        foreach (var test in Tests)
        {
            try
            {
                await test.Run();
                Console.WriteLine($"PASS {test.Name}");
            }
            catch (Exception exception)
            {
                failures.Add($"FAIL {test.Name}: {exception.Message}");
                Console.WriteLine(failures[^1]);
            }
        }

        Console.WriteLine($"共 {Tests.Count} 项，通过 {Tests.Count - failures.Count} 项，失败 {failures.Count} 项。");
        return failures.Count == 0 ? 0 : 1;
    }

    private static async Task<int> RunWordSmokeTest()
    {
        if (Type.GetTypeFromProgID("Word.Application", throwOnError: false) is null)
        {
            Console.WriteLine("SKIP Microsoft Word COM is not registered.");
            return 2;
        }

        using var scope = new TestScope();
        var original = Path.Combine(scope.Root, "旧版本.docx");
        var revised = Path.Combine(scope.Root, "新版本.docx");
        var output = Path.Combine(scope.Root, "真实Word对比结果.docx");
        var staRunner = new OfficeStaRunner();
        await staRunner.RunAsync(() =>
        {
            CreateWordSmokeDocuments(original, revised);
            return true;
        });

        var log = new LocalLogService(Path.Combine(scope.Root, "Logs"));
        var engine = new MicrosoftWordCompareEngine(staRunner, log);
        var result = await engine.CompareAsync(new CompareRequest
        {
            OriginalFilePath = original,
            RevisedFilePath = revised,
            OutputFilePath = output,
            CompareGranularity = CompareGranularity.Character,
            AutoOpenResult = false
        });

        var validOutput = result.Success && File.Exists(output) && new FileInfo(output).Length > 0;
        Console.WriteLine($"WORD_SMOKE Success={result.Success} OutputExists={validOutput} Error={result.ErrorMessage}");
        return validOutput ? 0 : 1;
    }

    private static void CreateWordSmokeDocuments(string originalPath, string revisedPath)
    {
        object? application = null;
        object? documents = null;
        object? document = null;
        object? range = null;
        try
        {
            var type = Type.GetTypeFromProgID("Word.Application", throwOnError: true)!;
            application = Activator.CreateInstance(type)!;
            dynamic word = application;
            word.Visible = false;
            word.DisplayAlerts = 0;
            documents = word.Documents;

            document = ((dynamic)documents).Add();
            range = ((dynamic)document).Content;
            ((dynamic)range).Text = "甲方应于2026年8月1日前支付人民币100万元。";
            ((dynamic)document).SaveAs2(originalPath, 12, AddToRecentFiles: false);
            ((dynamic)document).Close(0);
            Release(ref range);
            Release(ref document);

            document = ((dynamic)documents).Add();
            range = ((dynamic)document).Content;
            ((dynamic)range).Text = "甲方应于2026年8月15日前支付人民币120万元。新增一条。";
            ((dynamic)document).SaveAs2(revisedPath, 12, AddToRecentFiles: false);
            ((dynamic)document).Close(0);
            Release(ref range);
            Release(ref document);
            word.Quit(0);
        }
        finally
        {
            try { if (document is not null) ((dynamic)document).Close(0); } catch { }
            try { if (application is not null) ((dynamic)application).Quit(0); } catch { }
            Release(ref range);
            Release(ref document);
            Release(ref documents);
            Release(ref application);
        }
    }

    private static void Release(ref object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            Marshal.FinalReleaseComObject(value);
        }

        value = null;
    }

    private static Task FileExtensionValidation()
    {
        using var scope = new TestScope();
        var docx = scope.CreateFile("有效 文档.docx", "x");
        var pdf = scope.CreateFile("无效.pdf", "x");
        var empty = scope.CreateFile("空.doc", string.Empty);
        var service = new FileValidationService();

        Assert.True(service.ValidateDocument(docx).IsValid);
        Assert.False(service.ValidateDocument(pdf).IsValid);
        Assert.Contains("0字节", service.ValidateDocument(empty).ErrorMessage);
        return Task.CompletedTask;
    }

    private static Task SameFileValidation()
    {
        using var scope = new TestScope();
        var file = scope.CreateFile("同一.docx", "x");
        var result = new FileValidationService().ValidatePair(file, Path.Combine(scope.Root, ".", "同一.docx"));
        Assert.False(result.IsValid);
        Assert.Contains("不能是同一个文件", result.ErrorMessage);
        return Task.CompletedTask;
    }

    private static Task OutputFileNameGeneration()
    {
        using var scope = new TestScope();
        var revised = scope.CreateFile("融资方案 V3(定稿).docx", "x");
        var service = new OutputPathService(_ => true, _ => false, scope.Fallback);
        var result = service.CreateOutputPath(revised, new DateTime(2026, 8, 1, 22, 35, 0));
        Assert.Equal("融资方案 V3(定稿)_对比结果_20260801_223500.docx", Path.GetFileName(result.Path));
        Assert.False(result.UsedFallback);
        return Task.CompletedTask;
    }

    private static Task PairOrderingByModificationTime()
    {
        using var scope = new TestScope();
        var older = scope.CreateFile("较早版本.docx", "old");
        var newer = scope.CreateFile("较新版本.docx", "new");
        File.SetLastWriteTimeUtc(older, new DateTime(2026, 8, 1, 10, 0, 0, DateTimeKind.Utc));
        File.SetLastWriteTimeUtc(newer, new DateTime(2026, 8, 1, 11, 0, 0, DateTimeKind.Utc));

        var ordered = DocumentPairOrderingService.OrderByLastWriteTime(newer, older);

        Assert.Equal(Path.GetFullPath(older), ordered.OriginalPath);
        Assert.Equal(Path.GetFullPath(newer), ordered.RevisedPath);
        Assert.True(ordered.OrderedByModificationTime);
        Assert.True(ordered.WasSwapped);
        return Task.CompletedTask;
    }

    private static Task OutputCollisionAddsSequence()
    {
        using var scope = new TestScope();
        var revised = scope.CreateFile("报告.docx", "x");
        var first = Path.Combine(scope.Root, "报告_对比结果_20260801_223500.docx");
        var service = new OutputPathService(_ => true, path => path.Equals(first, StringComparison.OrdinalIgnoreCase), scope.Fallback);
        var result = service.CreateOutputPath(revised, new DateTime(2026, 8, 1, 22, 35, 0));
        Assert.Equal("报告_对比结果_20260801_223500_2.docx", Path.GetFileName(result.Path));
        return Task.CompletedTask;
    }

    private static Task OutputFallsBack()
    {
        using var scope = new TestScope();
        var revised = scope.CreateFile("新版.docx", "x");
        var service = new OutputPathService(
            directory => directory.Equals(scope.Fallback, StringComparison.OrdinalIgnoreCase),
            _ => false,
            scope.Fallback);
        var result = service.CreateOutputPath(revised, new DateTime(2026, 8, 1, 1, 2, 3));
        Assert.True(result.UsedFallback);
        Assert.Equal(scope.Fallback, Path.GetDirectoryName(result.Path));
        return Task.CompletedTask;
    }

    private static async Task AutomaticEngineOrder()
    {
        var log = new FakeLogService();
        var wps = new FakeEngine(CompareEngineKind.Wps, "WPS文字", available: true, succeeds: true);
        var word = new FakeEngine(CompareEngineKind.MicrosoftWord, "Microsoft Word", available: true, succeeds: true);
        var coordinator = new CompareCoordinator(new CompareEngineDetector(new[] { wps, word }), log);

        var first = await coordinator.CompareAsync(CreateRequest(), CompareEngineKind.Auto, null);
        Assert.True(first.Success);
        Assert.Equal(1, wps.CompareCount);
        Assert.Equal(0, word.CompareCount);

        wps.Reset();
        word.Reset();
        var second = await coordinator.CompareAsync(CreateRequest(), CompareEngineKind.Auto, CompareEngineKind.MicrosoftWord);
        Assert.True(second.Success);
        Assert.Equal(0, wps.CompareCount);
        Assert.Equal(1, word.CompareCount);
    }

    private static async Task ManualEngineDoesNotFallback()
    {
        var log = new FakeLogService();
        var wps = new FakeEngine(CompareEngineKind.Wps, "WPS文字", available: true, succeeds: false, CompareFailureKind.Unsupported);
        var word = new FakeEngine(CompareEngineKind.MicrosoftWord, "Microsoft Word", available: true, succeeds: true);
        var coordinator = new CompareCoordinator(new CompareEngineDetector(new[] { wps, word }), log);
        var result = await coordinator.CompareAsync(CreateRequest(), CompareEngineKind.Wps, null);
        Assert.False(result.Success);
        Assert.Equal(1, wps.CompareCount);
        Assert.Equal(0, word.CompareCount);
    }

    private static Task CommandLineParsing()
    {
        using var scope = new TestScope();
        var one = scope.CreateFile("旧 版本.doc", "x");
        var two = scope.CreateFile("新版本（中文）.docx", "x");
        var three = scope.CreateFile("第三个.docx", "x");
        var parser = new CommandLineParser(new FileValidationService());
        var result = parser.Parse(new[] { one, two, three });
        Assert.Equal(2, result.ValidFiles.Count);
        Assert.Equal(Path.GetFullPath(one), result.ValidFiles[0]);
        Assert.Equal(Path.GetFullPath(two), result.ValidFiles[1]);
        Assert.Contains("超过两个", result.Warning);
        return Task.CompletedTask;
    }

    private static Task SettingsRoundTrip()
    {
        using var scope = new TestScope();
        var path = Path.Combine(scope.Root, "settings", "settings.json");
        var service = new SettingsService(path);
        var expected = new AppSettings
        {
            SelectedEngine = CompareEngineKind.Wps,
            LastSuccessfulEngine = CompareEngineKind.MicrosoftWord,
            Granularity = CompareGranularity.Word,
            CompareMoves = false,
            AutoOpenResult = false,
            Window = new WindowPlacement { Width = 1234, Height = 777, Left = 20, Top = 30, IsMaximized = true }
        };
        service.Save(expected);
        var actual = service.Load();
        Assert.Equal(expected, actual);
        return Task.CompletedTask;
    }

    private static CompareRequest CreateRequest() => new()
    {
        OriginalFilePath = "old.docx",
        RevisedFilePath = "new.docx",
        OutputFilePath = "result.docx"
    };

    private sealed class FakeEngine : ICompareEngine
    {
        private readonly bool _available;
        private readonly bool _succeeds;
        private readonly CompareFailureKind _failureKind;

        public FakeEngine(CompareEngineKind kind, string name, bool available, bool succeeds, CompareFailureKind failureKind = CompareFailureKind.Unknown)
        {
            Kind = kind;
            Name = name;
            _available = available;
            _succeeds = succeeds;
            _failureKind = failureKind;
        }

        public string Name { get; }
        public CompareEngineKind Kind { get; }
        public int CompareCount { get; private set; }
        public bool IsAvailable() => _available;

        public Task<CompareResult> CompareAsync(CompareRequest request, CancellationToken cancellationToken = default)
        {
            CompareCount++;
            return Task.FromResult(_succeeds
                ? CompareResult.Succeeded(Name, request.OutputFilePath)
                : CompareResult.Failed(Name, "失败", _failureKind));
        }

        public void Reset() => CompareCount = 0;
    }

    private sealed class FakeLogService : ILogService
    {
        public string LogDirectory => string.Empty;
        public void Info(string message) { }
        public void Error(string message, Exception exception) { }
    }

    private sealed class TestScope : IDisposable
    {
        public TestScope()
        {
            Root = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "TestArtifacts", Guid.NewGuid().ToString("N")));
            Fallback = Path.Combine(Root, "fallback");
            Directory.CreateDirectory(Root);
        }

        public string Root { get; }
        public string Fallback { get; }

        public string CreateFile(string name, string content)
        {
            var path = Path.Combine(Root, name);
            File.WriteAllText(path, content);
            return path;
        }

        public void Dispose()
        {
            var expectedParent = Path.GetFullPath(Path.Combine(Environment.CurrentDirectory, "TestArtifacts"));
            if (Root.StartsWith(expectedParent + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) && Directory.Exists(Root))
            {
                Directory.Delete(Root, recursive: true);
            }
        }
    }

    private static class Assert
    {
        public static void True(bool value)
        {
            if (!value) throw new InvalidOperationException("期望为 true，实际为 false。");
        }

        public static void False(bool value)
        {
            if (value) throw new InvalidOperationException("期望为 false，实际为 true。");
        }

        public static void Equal<T>(T expected, T actual)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new InvalidOperationException($"期望：{expected}；实际：{actual}。");
            }
        }

        public static void Contains(string expected, string? actual)
        {
            if (actual is null || !actual.Contains(expected, StringComparison.Ordinal))
            {
                throw new InvalidOperationException($"期望包含“{expected}”，实际为“{actual}”。");
            }
        }
    }
}
