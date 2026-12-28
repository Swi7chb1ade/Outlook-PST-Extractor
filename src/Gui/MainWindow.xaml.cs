using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using PstExtractor.Core;

namespace PstExtractor.Gui;

public partial class MainWindow : Window, IExportObserver
{
    private static readonly TimeSpan ProgressInterval = TimeSpan.FromMilliseconds(100);
    private readonly Stopwatch _sinceProgress = new();
    private readonly List<string> _errors = [];
    private CancellationTokenSource? _export;
    private OutlookPromptWatcher? _promptWatcher;
    private int _exported;
    private bool _closeWhenDone;

    public MainWindow() => InitializeComponent();

    private bool IsExporting => _export is not null;

    private void OnAbout(object sender, RoutedEventArgs e) => new AboutWindow { Owner = this }.ShowDialog();

    private void OnBrowsePst(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Title = "Choose a PST file", Filter = "Outlook data file (*.pst)|*.pst" };
        if (dialog.ShowDialog(this) == true)
        {
            SelectPst(dialog.FileName);
        }
    }

    private void OnBrowseOutput(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFolderDialog { Title = "Choose an output folder" };
        if (dialog.ShowDialog(this) == true)
        {
            ShowPath(OutputBox, OutputHint, dialog.FolderName);
            SelectionChanged();
        }
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = !IsExporting && DroppedPst(e) is not null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (!IsExporting && DroppedPst(e) is { } path)
        {
            SelectPst(path);
        }
    }

    private static string? DroppedPst(DragEventArgs e) =>
        e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } files &&
        string.Equals(Path.GetExtension(files[0]), ".pst", StringComparison.OrdinalIgnoreCase)
            ? files[0]
            : null;

    private void SelectPst(string path)
    {
        ShowPath(PstBox, PstHint, path);

        var state = PstPassword.Detect(path);
        PasswordText.Text = state == PasswordState.Protected
            ? "This PST has a password. Outlook will ask for it when the export starts."
            : "Couldn't check this PST for a password. If it has one, Outlook will ask for it.";
        PasswordNotice.Visibility = state == PasswordState.None ? Visibility.Collapsed : Visibility.Visible;
        SelectionChanged();
    }

    private static void ShowPath(TextBox box, UIElement hint, string path)
    {
        box.Text = path;
        box.ToolTip = path;
        hint.Visibility = Visibility.Collapsed;

        // Show the end of a long path, where the name is.
        box.UpdateLayout();
        box.ScrollToHorizontalOffset(double.MaxValue);
    }

    private void SelectionChanged()
    {
        ExportButton.IsEnabled = PstBox.Text.Length > 0 && OutputBox.Text.Length > 0;
        StatusPanel.Visibility = Visibility.Collapsed;
    }

    private async void OnExport(object sender, RoutedEventArgs e)
    {
        var pstPath = PstBox.Text;
        var outputPath = OutputBox.Text;
        var mayPrompt = PasswordNotice.Visibility == Visibility.Visible;

        _exported = 0;
        _errors.Clear();
        _export = new CancellationTokenSource();
        SetExporting(true);
        ShowStatus("Opening the PST in Outlook…", mayPrompt ? "Enter the password in the Outlook window if it asks." : "");
        _promptWatcher = mayPrompt ? new OutlookPromptWatcher() : null;

        try
        {
            var result = await RunOnStaThread(() => PstExporter.Export(pstPath, outputPath, this, _export.Token));
            var skipped = result.Skipped > 0 ? $"{Count(result.Skipped, "non-email item")} skipped." : "";
            if (result.Failed > 0)
            {
                ShowStatus($"{Count(result.Exported, "email")} exported, {result.Failed:N0} failed", skipped);
            }
            else
            {
                ShowStatus($"{Count(result.Exported, "email")} exported", skipped);
            }
        }
        catch (OperationCanceledException)
        {
            ShowStatus("Export cancelled", $"{Count(_exported, "email")} exported before you cancelled.");
        }
        catch (Exception ex)
        {
            ShowStatus("Export stopped", ex.GetBaseException().Message);
        }
        finally
        {
            StopWatchingForPrompt();
            _export.Dispose();
            _export = null;
            SetExporting(false);
        }

        if (_closeWhenDone)
        {
            Close();
        }
    }

    // Outlook's COM objects need a single-threaded apartment, and must stay off the UI thread.
    private static Task<T> RunOnStaThread<T>(Func<T> work)
    {
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                completion.SetResult(work());
            }
            catch (Exception ex)
            {
                completion.SetException(ex);
            }
        })
        {
            IsBackground = true
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return completion.Task;
    }

    void IExportObserver.StoreOpened() => Dispatcher.BeginInvoke(StopWatchingForPrompt);

    void IExportObserver.Progress(string folder, int exported)
    {
        _exported = exported;
        if (_sinceProgress.IsRunning && _sinceProgress.Elapsed < ProgressInterval)
        {
            return;
        }

        _sinceProgress.Restart();
        Dispatcher.BeginInvoke(() =>
        {
            if (_export is { IsCancellationRequested: false })
            {
                ShowStatus($"{Count(exported, "email")} exported", folder);
            }
        });
    }

    void IExportObserver.Error(string message)
    {
        lock (_errors)
        {
            _errors.Add(message);
        }
    }

    private void SetExporting(bool exporting)
    {
        Inputs.IsEnabled = !exporting;
        ExportButton.Visibility = exporting ? Visibility.Collapsed : Visibility.Visible;
        CancelButton.Visibility = exporting ? Visibility.Visible : Visibility.Collapsed;
        CancelButton.IsEnabled = exporting;
        Progress.Visibility = exporting ? Visibility.Visible : Visibility.Collapsed;
        StatusPanel.Visibility = Visibility.Visible;
        OpenFolder.Visibility = !exporting && _exported > 0 ? Visibility.Visible : Visibility.Collapsed;

        lock (_errors)
        {
            ErrorList.Text = string.Join(Environment.NewLine, _errors);
        }

        ErrorList.Visibility = !exporting && ErrorList.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private void ShowStatus(string title, string detail)
    {
        StatusTitle.Text = title;
        StatusDetail.Text = detail;
        StatusDetail.Visibility = detail.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private static string Count(int count, string noun) => $"{count:N0} {noun}{(count == 1 ? "" : "s")}";

    private void OnCancel(object sender, RoutedEventArgs e) => RequestCancel();

    private void RequestCancel()
    {
        _export?.Cancel();
        CancelButton.IsEnabled = false;
        ShowStatus("Cancelling…", _promptWatcher is null ? "" : "Close Outlook's password window if it is still open.");
    }

    private void OnOpenFolder(object sender, RoutedEventArgs e)
    {
        try
        {
            Process.Start(new ProcessStartInfo(OutputBox.Text) { UseShellExecute = true });
        }
        catch (Win32Exception ex)
        {
            ShowStatus("Couldn't open the folder", ex.Message);
        }
    }

    private void OnClosing(object sender, CancelEventArgs e)
    {
        // Let the export stop cleanly so the PST is removed from Outlook. A second close quits at once.
        if (IsExporting && !_closeWhenDone)
        {
            e.Cancel = true;
            _closeWhenDone = true;
            RequestCancel();
        }
    }

    private void StopWatchingForPrompt()
    {
        _promptWatcher?.Dispose();
        _promptWatcher = null;
    }
}
