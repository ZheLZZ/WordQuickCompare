using System.Windows;
using WordQuickCompare.App.ViewModels;
using WordQuickCompare.Core.Abstractions;
using WordQuickCompare.Core.Engines;
using WordQuickCompare.Core.Infrastructure;
using WordQuickCompare.Core.Services;

namespace WordQuickCompare.App;

public partial class App : Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        ILogService log = new LocalLogService();
        log.Info("应用启动。");
        var validation = new FileValidationService();
        var settingsService = new SettingsService();
        var settings = settingsService.Load();
        var staRunner = new OfficeStaRunner();
        var engines = new ICompareEngine[]
        {
            new WpsCompareEngine(staRunner, log),
            new MicrosoftWordCompareEngine(staRunner, log)
        };
        var detector = new CompareEngineDetector(engines);
        var coordinator = new CompareCoordinator(detector, log);
        var outputPathService = new OutputPathService();
        var commandLineParser = new CommandLineParser(validation);

        var viewModel = new MainViewModel(
            validation,
            outputPathService,
            detector,
            coordinator,
            settingsService,
            log,
            settings);
        viewModel.ApplyStartupArguments(commandLineParser.Parse(e.Args));

        var window = new MainWindow(viewModel, settings.Window);
        MainWindow = window;
        window.Show();
    }
}
