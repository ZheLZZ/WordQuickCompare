using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using WordQuickCompare.App.ViewModels;
using WordQuickCompare.Core.Models;

namespace WordQuickCompare.App;

public partial class MainWindow : Window
{
    private readonly MainViewModel _viewModel;

    public MainWindow(MainViewModel viewModel, WindowPlacement placement)
    {
        InitializeComponent();
        _viewModel = viewModel;
        DataContext = viewModel;
        RestorePlacement(placement);
        Closing += OnClosing;
    }

    private void RestorePlacement(WindowPlacement placement)
    {
        Width = Math.Max(MinWidth, placement.Width);
        Height = Math.Max(MinHeight, placement.Height);

        if (placement.Left is double left && placement.Top is double top &&
            left < SystemParameters.VirtualScreenLeft + SystemParameters.VirtualScreenWidth - 100 &&
            top < SystemParameters.VirtualScreenTop + SystemParameters.VirtualScreenHeight - 100 &&
            left + Width > SystemParameters.VirtualScreenLeft + 100 &&
            top + Height > SystemParameters.VirtualScreenTop + 100)
        {
            WindowStartupLocation = WindowStartupLocation.Manual;
            Left = left;
            Top = top;
        }

        if (placement.IsMaximized)
        {
            Loaded += (_, _) => WindowState = WindowState.Maximized;
        }
    }

    private void OnClosing(object? sender, CancelEventArgs e)
    {
        var bounds = RestoreBounds;
        _viewModel.SaveSettings(new WindowPlacement
        {
            Width = Math.Max(MinWidth, bounds.Width),
            Height = Math.Max(MinHeight, bounds.Height),
            Left = bounds.Left,
            Top = bounds.Top,
            IsMaximized = WindowState == WindowState.Maximized
        });
    }

    private void DropZone_DragEnter(object sender, DragEventArgs e) => UpdateDropZone(sender, e, true);
    private void DropZone_DragOver(object sender, DragEventArgs e) => UpdateDropZone(sender, e, true);
    private void DropZone_DragLeave(object sender, DragEventArgs e) => UpdateDropZone(sender, e, false);

    private void PairDropZone_DragEnter(object sender, DragEventArgs e) => UpdatePairDropZone(e, true);
    private void PairDropZone_DragOver(object sender, DragEventArgs e) => UpdatePairDropZone(e, true);
    private void PairDropZone_DragLeave(object sender, DragEventArgs e) => UpdatePairDropZone(e, false);

    private void UpdatePairDropZone(DragEventArgs e, bool isOver)
    {
        var files = e.Data.GetDataPresent(DataFormats.FileDrop)
            ? e.Data.GetData(DataFormats.FileDrop) as string[]
            : null;
        var accepted = isOver && files is { Length: >= 2 };
        _viewModel.IsPairDragOver = accepted;
        e.Effects = accepted ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void PairDropZone_Drop(object sender, DragEventArgs e)
    {
        _viewModel.IsPairDragOver = false;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] { Length: >= 2 } files)
        {
            _viewModel.ApplyWindowDrop(files);
        }

        e.Handled = true;
    }

    private void UpdateDropZone(object sender, DragEventArgs e, bool isOver)
    {
        var files = e.Data.GetDataPresent(DataFormats.FileDrop)
            ? e.Data.GetData(DataFormats.FileDrop) as string[]
            : null;
        var hasSingleFile = files is { Length: 1 };
        var accepted = isOver && hasSingleFile;
        _viewModel.IsOriginalDragOver = ReferenceEquals(sender, OriginalDropZone) && accepted;
        _viewModel.IsRevisedDragOver = ReferenceEquals(sender, RevisedDropZone) && accepted;
        e.Effects = accepted ? DragDropEffects.Copy : DragDropEffects.None;
        // Multiple files belong to the whole-window handler, even when the pointer is over a card.
        e.Handled = hasSingleFile;
    }

    private void DropZone_Drop(object sender, DragEventArgs e)
    {
        _viewModel.IsOriginalDragOver = false;
        _viewModel.IsRevisedDragOver = false;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } files)
        {
            if (ReferenceEquals(sender, OriginalDropZone))
            {
                _viewModel.SetOriginalFile(files[0]);
            }
            else
            {
                _viewModel.SetRevisedFile(files[0]);
            }
            e.Handled = true;
            return;
        }

        e.Handled = false;
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop)
            ? DragDropEffects.Copy
            : DragDropEffects.None;
        e.Handled = true;
    }

    private void Window_Drop(object sender, DragEventArgs e)
    {
        _viewModel.IsPairDragOver = false;
        if (e.Data.GetData(DataFormats.FileDrop) is string[] files)
        {
            _viewModel.ApplyWindowDrop(files);
        }

        e.Handled = true;
    }
}
