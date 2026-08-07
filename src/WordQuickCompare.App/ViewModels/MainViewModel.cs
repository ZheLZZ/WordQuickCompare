using System.Diagnostics;
using System.IO;
using System.Windows.Input;
using Microsoft.Win32;
using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Models;
using WordQuickCompare.Core.Services;

namespace WordQuickCompare.App.ViewModels;

public sealed record EngineChoice(CompareEngineKind Kind, string Label);

public sealed class MainViewModel : ObservableObject
{
    private readonly FileValidationService _validation;
    private readonly OutputPathService _outputPathService;
    private readonly CompareEngineDetector _detector;
    private readonly CompareCoordinator _coordinator;
    private readonly ISettingsService _settingsService;
    private readonly ILogService _log;
    private CompareEngineKind? _lastSuccessfulEngine;
    private WindowPlacement _windowPlacement;

    private string? _originalFilePath;
    private string? _revisedFilePath;
    private EngineChoice _selectedEngineChoice;
    private bool _isBusy;
    private string _statusText = "请选择旧版本和新版本文档。";
    private string _engineStatusText = "正在检测WPS和Word……";
    private string? _lastOutputPath;
    private bool _isPairDragOver;
    private bool _isOriginalDragOver;
    private bool _isRevisedDragOver;
    private bool _isCharacterGranularity;
    private bool _autoOpenResult;
    private bool _compareFormatting;
    private bool _compareComments;
    private bool _compareHeaders;
    private bool _compareFootnotes;
    private bool _compareTextboxes;
    private bool _compareFields;
    private bool _compareTables;
    private bool _compareWhitespace;
    private bool _compareCaseChanges;
    private bool _compareMoves;

    public MainViewModel(
        FileValidationService validation,
        OutputPathService outputPathService,
        CompareEngineDetector detector,
        CompareCoordinator coordinator,
        ISettingsService settingsService,
        ILogService log,
        AppSettings settings)
    {
        _validation = validation;
        _outputPathService = outputPathService;
        _detector = detector;
        _coordinator = coordinator;
        _settingsService = settingsService;
        _log = log;
        _lastSuccessfulEngine = settings.LastSuccessfulEngine;
        _windowPlacement = settings.Window;

        EngineChoices = new[]
        {
            new EngineChoice(CompareEngineKind.Auto, "自动选择"),
            new EngineChoice(CompareEngineKind.Wps, "WPS文字"),
            new EngineChoice(CompareEngineKind.MicrosoftWord, "Microsoft Word")
        };
        _selectedEngineChoice = EngineChoices.FirstOrDefault(choice => choice.Kind == settings.SelectedEngine)
            ?? EngineChoices[0];
        _isCharacterGranularity = settings.Granularity == CompareGranularity.Character;
        _autoOpenResult = settings.AutoOpenResult;
        _compareFormatting = settings.CompareFormatting;
        _compareComments = settings.CompareComments;
        _compareHeaders = settings.CompareHeaders;
        _compareFootnotes = settings.CompareFootnotes;
        _compareTextboxes = settings.CompareTextboxes;
        _compareFields = settings.CompareFields;
        _compareTables = settings.CompareTables;
        _compareWhitespace = settings.CompareWhitespace;
        _compareCaseChanges = settings.CompareCaseChanges;
        _compareMoves = settings.CompareMoves;

        SelectOriginalCommand = new RelayCommand(() => SelectFile(isOriginal: true));
        SelectRevisedCommand = new RelayCommand(() => SelectFile(isOriginal: false));
        ClearOriginalCommand = new RelayCommand(() => OriginalFilePath = null, () => OriginalFilePath is not null);
        ClearRevisedCommand = new RelayCommand(() => RevisedFilePath = null, () => RevisedFilePath is not null);
        SwapCommand = new RelayCommand(SwapFiles, () => OriginalFilePath is not null || RevisedFilePath is not null);
        StartCompareCommand = new AsyncRelayCommand(StartCompareAsync, CanStartCompare);
        OpenResultCommand = new RelayCommand(OpenResult, () => LastOutputPath is not null && File.Exists(LastOutputPath));
        OpenOutputFolderCommand = new RelayCommand(OpenOutputFolder, () => LastOutputPath is not null && File.Exists(LastOutputPath));
        OpenLogDirectoryCommand = new RelayCommand(() => OpenPath(_log.LogDirectory));

        RefreshEngineStatus();
    }

    public IReadOnlyList<EngineChoice> EngineChoices { get; }

    public string? OriginalFilePath
    {
        get => _originalFilePath;
        private set
        {
            if (SetProperty(ref _originalFilePath, value))
            {
                OnPropertyChanged(nameof(OriginalFileName));
                OnPropertyChanged(nameof(OriginalPathDisplay));
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }

    public string? RevisedFilePath
    {
        get => _revisedFilePath;
        private set
        {
            if (SetProperty(ref _revisedFilePath, value))
            {
                OnPropertyChanged(nameof(RevisedFileName));
                OnPropertyChanged(nameof(RevisedPathDisplay));
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }

    public string OriginalFileName => OriginalFilePath is null ? "尚未选择文件" : Path.GetFileName(OriginalFilePath);
    public string RevisedFileName => RevisedFilePath is null ? "尚未选择文件" : Path.GetFileName(RevisedFilePath);
    public string OriginalPathDisplay => OriginalFilePath ?? "将原始文档拖到这里";
    public string RevisedPathDisplay => RevisedFilePath ?? "将修改后的文档拖到这里";

    public EngineChoice SelectedEngineChoice
    {
        get => _selectedEngineChoice;
        set => SetProperty(ref _selectedEngineChoice, value);
    }

    public bool IsBusy
    {
        get => _isBusy;
        private set
        {
            if (SetProperty(ref _isBusy, value))
            {
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }

    public string StatusText
    {
        get => _statusText;
        private set => SetProperty(ref _statusText, value);
    }

    public string EngineStatusText
    {
        get => _engineStatusText;
        private set => SetProperty(ref _engineStatusText, value);
    }

    public string? LastOutputPath
    {
        get => _lastOutputPath;
        private set
        {
            if (SetProperty(ref _lastOutputPath, value))
            {
                OnPropertyChanged(nameof(HasResult));
                CommandManager.InvalidateRequerySuggested();
            }
        }
    }

    public bool HasResult => LastOutputPath is not null;

    public bool IsPairDragOver
    {
        get => _isPairDragOver;
        set => SetProperty(ref _isPairDragOver, value);
    }

    public bool IsOriginalDragOver
    {
        get => _isOriginalDragOver;
        set => SetProperty(ref _isOriginalDragOver, value);
    }

    public bool IsRevisedDragOver
    {
        get => _isRevisedDragOver;
        set => SetProperty(ref _isRevisedDragOver, value);
    }

    public bool IsCharacterGranularity
    {
        get => _isCharacterGranularity;
        set
        {
            if (SetProperty(ref _isCharacterGranularity, value))
            {
                OnPropertyChanged(nameof(IsWordGranularity));
            }
        }
    }

    public bool IsWordGranularity
    {
        get => !IsCharacterGranularity;
        set
        {
            if (value)
            {
                IsCharacterGranularity = false;
            }
        }
    }

    public bool AutoOpenResult { get => _autoOpenResult; set => SetProperty(ref _autoOpenResult, value); }
    public bool CompareFormatting { get => _compareFormatting; set => SetProperty(ref _compareFormatting, value); }
    public bool CompareComments { get => _compareComments; set => SetProperty(ref _compareComments, value); }
    public bool CompareHeaders { get => _compareHeaders; set => SetProperty(ref _compareHeaders, value); }
    public bool CompareFootnotes { get => _compareFootnotes; set => SetProperty(ref _compareFootnotes, value); }
    public bool CompareTextboxes { get => _compareTextboxes; set => SetProperty(ref _compareTextboxes, value); }
    public bool CompareFields { get => _compareFields; set => SetProperty(ref _compareFields, value); }
    public bool CompareTables { get => _compareTables; set => SetProperty(ref _compareTables, value); }
    public bool CompareWhitespace { get => _compareWhitespace; set => SetProperty(ref _compareWhitespace, value); }
    public bool CompareCaseChanges { get => _compareCaseChanges; set => SetProperty(ref _compareCaseChanges, value); }
    public bool CompareMoves { get => _compareMoves; set => SetProperty(ref _compareMoves, value); }

    public ICommand SelectOriginalCommand { get; }
    public ICommand SelectRevisedCommand { get; }
    public ICommand ClearOriginalCommand { get; }
    public ICommand ClearRevisedCommand { get; }
    public ICommand SwapCommand { get; }
    public ICommand StartCompareCommand { get; }
    public ICommand OpenResultCommand { get; }
    public ICommand OpenOutputFolderCommand { get; }
    public ICommand OpenLogDirectoryCommand { get; }

    public void SetOriginalFile(string path) => TrySetFile(path, isOriginal: true);
    public void SetRevisedFile(string path) => TrySetFile(path, isOriginal: false);

    public void ApplyWindowDrop(IReadOnlyList<string> files)
    {
        if (files.Count >= 2)
        {
            var pair = DocumentPairOrderingService.OrderByLastWriteTime(files[0], files[1]);
            TrySetFile(pair.OriginalPath, isOriginal: true);
            TrySetFile(pair.RevisedPath, isOriginal: false);

            var orderMessage = pair.OrderedByModificationTime
                ? "已按修改时间排列：较早的文件为旧版本，较新的文件为新版本；可使用“交换”调整。"
                : "两个文件的修改时间相同或无法读取，已保留拖入顺序；可使用“交换”调整。";
            if (files.Count > 2)
            {
                orderMessage = $"一次仅处理两个文件，已取前两个。{orderMessage}";
            }

            StatusText = orderMessage;

            return;
        }

        if (files.Count == 1)
        {
            TrySetFile(files[0], isOriginal: OriginalFilePath is null || RevisedFilePath is not null);
        }
    }

    public void ApplyStartupArguments(CommandLineParseResult result)
    {
        if (result.ValidFiles.Count >= 1)
        {
            OriginalFilePath = result.ValidFiles[0];
        }

        if (result.ValidFiles.Count >= 2)
        {
            RevisedFilePath = result.ValidFiles[1];
        }

        if (result.ValidFiles.Count > 0)
        {
            StatusText = result.Warning ?? "已载入启动参数中的文档，请确认旧版和新版顺序后开始比较。";
        }
        else if (result.Warning is not null)
        {
            StatusText = result.Warning;
        }
    }

    public void SaveSettings(WindowPlacement? placement = null)
    {
        if (placement is not null)
        {
            _windowPlacement = placement;
        }

        try
        {
            _settingsService.Save(CreateSettings());
        }
        catch (Exception exception)
        {
            _log.Error("保存设置失败。", exception);
        }
    }

    private void SelectFile(bool isOriginal)
    {
        var dialog = new OpenFileDialog
        {
            Title = isOriginal ? "选择旧版本文档" : "选择新版本文档",
            Filter = "Word文档 (*.docx;*.doc)|*.docx;*.doc",
            Multiselect = false,
            CheckFileExists = true
        };

        if (dialog.ShowDialog() == true)
        {
            TrySetFile(dialog.FileName, isOriginal);
        }
    }

    private void TrySetFile(string path, bool isOriginal)
    {
        var validation = _validation.ValidateDocument(path);
        if (!validation.IsValid)
        {
            StatusText = validation.ErrorMessage ?? "所选文件无效。";
            return;
        }

        var fullPath = Path.GetFullPath(path);
        if (isOriginal)
        {
            OriginalFilePath = fullPath;
        }
        else
        {
            RevisedFilePath = fullPath;
        }

        var pairValidation = _validation.ValidatePair(OriginalFilePath, RevisedFilePath);
        StatusText = pairValidation.IsValid
            ? "文档已就绪。请确认旧版、新版顺序和磁盘中的保存状态。"
            : validation.IsValid ? "请选择另一个文档。" : validation.ErrorMessage!;
    }

    private void SwapFiles()
    {
        (OriginalFilePath, RevisedFilePath) = (RevisedFilePath, OriginalFilePath);
        StatusText = "已交换旧版本和新版本，请确认顺序。";
    }

    private bool CanStartCompare() =>
        !IsBusy && _validation.ValidatePair(OriginalFilePath, RevisedFilePath).IsValid;

    private async Task StartCompareAsync()
    {
        var validation = _validation.ValidatePair(OriginalFilePath, RevisedFilePath);
        if (!validation.IsValid)
        {
            StatusText = validation.ErrorMessage ?? "请选择两个有效文档。";
            return;
        }

        IsBusy = true;
        LastOutputPath = null;
        StatusText = "正在调用本机Office原生比较功能，请稍候……";
        try
        {
            OutputPathResult output;
            try
            {
                output = _outputPathService.CreateOutputPath(RevisedFilePath!);
            }
            catch (Exception exception)
            {
                _log.Error("生成输出路径失败。", exception);
                StatusText = "无法写入新版本所在目录或用户文档备用目录。";
                return;
            }

            var outputValidation = _validation.ValidatePair(OriginalFilePath, RevisedFilePath, output.Path);
            if (!outputValidation.IsValid)
            {
                StatusText = outputValidation.ErrorMessage!;
                return;
            }

            var request = new CompareRequest
            {
                OriginalFilePath = OriginalFilePath!,
                RevisedFilePath = RevisedFilePath!,
                OutputFilePath = output.Path,
                CompareGranularity = IsCharacterGranularity ? CompareGranularity.Character : CompareGranularity.Word,
                CompareFormatting = CompareFormatting,
                CompareComments = CompareComments,
                CompareHeaders = CompareHeaders,
                CompareFootnotes = CompareFootnotes,
                CompareTextboxes = CompareTextboxes,
                CompareFields = CompareFields,
                CompareTables = CompareTables,
                CompareWhitespace = CompareWhitespace,
                CompareCaseChanges = CompareCaseChanges,
                CompareMoves = CompareMoves,
                AutoOpenResult = AutoOpenResult
            };

            var result = await _coordinator.CompareAsync(
                request,
                SelectedEngineChoice.Kind,
                _lastSuccessfulEngine);

            if (!result.Success)
            {
                StatusText = result.ErrorMessage ?? "比较失败，请查看日志了解详细信息。";
                return;
            }

            LastOutputPath = result.OutputFilePath;
            _lastSuccessfulEngine = result.EngineName == "WPS文字"
                ? CompareEngineKind.Wps
                : CompareEngineKind.MicrosoftWord;
            var fallbackText = output.UsedFallback ? $" {output.Warning}" : string.Empty;
            StatusText = $"比较完成｜引擎：{result.EngineName}｜文件：{Path.GetFileName(result.OutputFilePath)}｜路径：{result.OutputFilePath}{fallbackText}";
            SaveSettings();
        }
        catch (Exception exception)
        {
            _log.Error("界面协调比较任务时发生异常。", exception);
            StatusText = "比较失败，请稍后重试并查看日志目录中的详细记录。";
        }
        finally
        {
            IsBusy = false;
        }
    }

    private void RefreshEngineStatus()
    {
        var status = _detector.Detect();
        var wps = status.First(item => item.Kind == CompareEngineKind.Wps);
        var word = status.First(item => item.Kind == CompareEngineKind.MicrosoftWord);
        EngineStatusText = $"WPS：{(wps.IsAvailable ? "已检测到" : "未检测到")}　　Word：{(word.IsAvailable ? "已检测到" : "未检测到")}";
        _log.Info($"引擎检测；WPS={wps.IsAvailable}；Word={word.IsAvailable}");
    }

    private void OpenResult()
    {
        if (LastOutputPath is not null)
        {
            OpenPath(LastOutputPath);
        }
    }

    private void OpenOutputFolder()
    {
        if (LastOutputPath is not null)
        {
            var directory = Path.GetDirectoryName(LastOutputPath);
            if (directory is not null)
            {
                OpenPath(directory);
            }
        }
    }

    private void OpenPath(string path)
    {
        try
        {
            Directory.CreateDirectory(path.EndsWith(Path.DirectorySeparatorChar) || Path.HasExtension(path)
                ? Path.GetDirectoryName(path) ?? path
                : path);
            Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception exception)
        {
            _log.Error("打开文件或目录失败。", exception);
            StatusText = "无法打开目标，请确认文件或目录仍然存在。";
        }
    }

    private AppSettings CreateSettings() => new()
    {
        SelectedEngine = SelectedEngineChoice.Kind,
        LastSuccessfulEngine = _lastSuccessfulEngine,
        Granularity = IsCharacterGranularity ? CompareGranularity.Character : CompareGranularity.Word,
        CompareFormatting = CompareFormatting,
        CompareComments = CompareComments,
        CompareHeaders = CompareHeaders,
        CompareFootnotes = CompareFootnotes,
        CompareTextboxes = CompareTextboxes,
        CompareFields = CompareFields,
        CompareTables = CompareTables,
        CompareWhitespace = CompareWhitespace,
        CompareCaseChanges = CompareCaseChanges,
        CompareMoves = CompareMoves,
        AutoOpenResult = AutoOpenResult,
        Window = _windowPlacement
    };
}
