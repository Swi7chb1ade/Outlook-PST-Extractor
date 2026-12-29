using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Shell;
using System.Windows.Threading;
using Microsoft.Win32;
using PstExtractor.Core;

namespace PstExtractor.Gui;

public partial class MainWindow : Window, IExportObserver
{
    private const int MaxErrorsShown = 500;
    private const string CloseDialogs = "Close any open Outlook dialog or password window.";
    private static readonly TimeSpan ProgressInterval = TimeSpan.FromMilliseconds(100);
    private static readonly TimeSpan SlowOutlook = TimeSpan.FromSeconds(10);
    private readonly DispatcherTimer _waitTimer = new() { Interval = TimeSpan.FromSeconds(1) };
    private readonly Stopwatch _sinceProgress = new();
    private readonly List<string> _errors = [];
    private CancellationTokenSource? _export;
    private OutlookPromptWatcher? _promptWatcher;
    private string _exportedTo = "";
    private long _buttonsSwapped;
    private long _lastActivity;
    private int _exported;
    private bool _closeWhenDone;
    private bool _mayPrompt;
    private bool _opening;
    private bool _storeNotClosed;
    private bool _waiting;

    public MainWindow()
    {
        InitializeComponent();
        _waitTimer.Tick += (_, _) => HintIfOutlookIsSlow();
    }

    private bool IsExporting => _export is not null;

    // Export and Cancel take each other's place, so the second click of a double-click lands on the other one.
    private bool ButtonsJustSwapped => Stopwatch.GetElapsedTime(_buttonsSwapped).TotalMilliseconds < GetDoubleClickTime();

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        FitToScreen(mayMove: true);
    }

    protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
    {
        base.OnRenderSizeChanged(sizeInfo);
        FitToScreen(mayMove: sizeInfo.NewSize.Height > sizeInfo.PreviousSize.Height);
    }

    protected override void OnLocationChanged(EventArgs e)
    {
        base.OnLocationChanged(e);
        FitToScreen(mayMove: false);
    }

    protected override void OnStateChanged(EventArgs e)
    {
        base.OnStateChanged(e);

        // The window may have grown while it was minimised. Wait for its restored size and position.
        Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () => FitToScreen(mayMove: true));
    }

    // The window grows downwards to show results, which could otherwise end up below a small screen.
    private void FitToScreen(bool mayMove)
    {
        if (WindowState != WindowState.Normal || WorkArea.Of(this) is not { } area)
        {
            return;
        }

        MaxHeight = area.Height;
        if (mayMove && Top + ActualHeight > area.Bottom)
        {
            Top = Math.Max(area.Top, area.Bottom - ActualHeight);
        }
    }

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

    private void OnKindsChanged(object sender, RoutedEventArgs e)
    {
        // The boxes start ticked, which raises this while the window is still being built.
        if (IsInitialized)
        {
            SelectionChanged();
        }
    }

    private ItemKinds SelectedKinds() =>
        (EmailsBox.IsChecked == true ? ItemKinds.Emails : ItemKinds.None) |
        (ContactsBox.IsChecked == true ? ItemKinds.Contacts : ItemKinds.None) |
        (CalendarBox.IsChecked == true ? ItemKinds.Calendar : ItemKinds.None);

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = !IsExporting && DroppedPst(e) is not null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        e.Handled = true;
        if (!IsExporting && DroppedPst(e) is { } path)
        {
            SelectPst(path);
        }
    }

    // Does not check that the file exists: this runs on the UI thread, and a network drive can be slow to answer.
    private static string? DroppedPst(DragEventArgs e) =>
        e.Data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } files &&
        string.Equals(Path.GetExtension(files[0]), ".pst", StringComparison.OrdinalIgnoreCase)
            ? files[0]
            : null;

    private async void SelectPst(string path)
    {
        if (path != PstBox.Text)
        {
            StatusPanel.Visibility = Visibility.Collapsed; // The last result was for another PST.
        }

        ShowPath(PstBox, PstHint, path);
        PasswordNotice.Visibility = Visibility.Collapsed;
        _mayPrompt = true; // Until the check says otherwise.
        SelectionChanged();

        // The PST may be on a slow network drive.
        var state = await Task.Run(() => PstPassword.Detect(path));
        if (PstBox.Text != path)
        {
            return; // Another PST was chosen meanwhile.
        }

        PasswordText.Text = state == PasswordState.Protected
            ? "This PST has a password. Outlook will ask for it when the export starts."
            : "Couldn't check this PST for a password. If it has one, Outlook will ask for it.";
        PasswordNotice.Visibility = state == PasswordState.None ? Visibility.Collapsed : Visibility.Visible;
        _mayPrompt = state != PasswordState.None;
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

    private void SelectionChanged() =>
        ExportButton.IsEnabled = !IsExporting && PstBox.Text.Length > 0 && OutputBox.Text.Length > 0 && SelectedKinds() != ItemKinds.None;

    private async void OnExport(object sender, RoutedEventArgs e)
    {
        if (IsExporting || ButtonsJustSwapped)
        {
            return;
        }

        var pstPath = PstBox.Text;
        var outputPath = OutputBox.Text;
        var kinds = SelectedKinds();
        var mayPrompt = _mayPrompt;

        _exported = 0;
        _exportedTo = outputPath;
        _errors.Clear();
        _export = new CancellationTokenSource();
        _opening = true;
        _storeNotClosed = false;
        SetExporting(true);
        ShowStatus("Opening the PST in Outlook…", mayPrompt ? "Enter the password in the Outlook window if it asks." : "");
        _promptWatcher = mayPrompt ? new OutlookPromptWatcher() : null;
        NoteActivity();
        _waiting = false;
        _waitTimer.Start();

        try
        {
            var result = await RunOnStaThread(() => PstExporter.Export(pstPath, outputPath, kinds, this, _export.Token));
            var skipped = result.Skipped > 0 ? $"{Count(result.Skipped, "other item")} skipped." : "";
            if (result.Failed > 0)
            {
                ShowStatus($"{Describe(result, kinds)} exported, {result.Failed:N0} failed", skipped);
            }
            else
            {
                ShowStatus($"{Describe(result, kinds)} exported", skipped);
            }
        }
        catch (Exception ex) when (ex is OperationCanceledException || _export.IsCancellationRequested)
        {
            ShowStatus("Export cancelled", $"{Count(_exported, "item")} exported before you cancelled.");
        }
        catch (Exception ex)
        {
            ShowStatus("Export stopped", ex.GetBaseException().Message);
        }
        finally
        {
            _opening = false;
            _waitTimer.Stop();
            StopWatchingForPrompt();
            _export.Dispose();
            _export = null;
            SetExporting(false);
        }

        // Stay open if there is a warning to read.
        if (_closeWhenDone && !_storeNotClosed)
        {
            Close();
        }

        _closeWhenDone = false;
    }

    // Runs on the export thread too.
    private void NoteActivity() => Volatile.Write(ref _lastActivity, Stopwatch.GetTimestamp());

    private void HintIfOutlookIsSlow()
    {
        if (_waiting || _export is null || Stopwatch.GetElapsedTime(Volatile.Read(ref _lastActivity)) < SlowOutlook)
        {
            return;
        }

        _waiting = true;
        if (_export.IsCancellationRequested)
        {
            ShowStatus("Cancelling…", CloseDialogs);
        }
        else
        {
            ShowStatus("Still waiting for Outlook…", "Check whether Outlook has a dialog or password window open.");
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

    void IExportObserver.StoreOpened()
    {
        NoteActivity();
        Dispatcher.BeginInvoke(() =>
        {
            _opening = false;
            StopWatchingForPrompt();
            if (_export is { IsCancellationRequested: false })
            {
                _waiting = false;
                ShowStatus("Counting items…", "");
            }
        });
    }

    void IExportObserver.Working() => NoteActivity();

    void IExportObserver.Progress(ExportProgress progress)
    {
        NoteActivity();
        _exported = progress.Exported;
        if (_sinceProgress.IsRunning && _sinceProgress.Elapsed < ProgressInterval)
        {
            return;
        }

        _sinceProgress.Restart();
        Dispatcher.BeginInvoke(() =>
        {
            if (_export is { IsCancellationRequested: false })
            {
                ShowProgress(progress);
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

    private void ShowProgress(ExportProgress progress)
    {
        _waiting = false;
        var fraction = progress.Total == 0 ? 0 : (double)progress.Processed / progress.Total;
        Progress.IsIndeterminate = false;
        Progress.Value = fraction;
        Taskbar.ProgressState = TaskbarItemProgressState.Normal;
        Taskbar.ProgressValue = fraction;
        var percent = progress.Total == 0 ? 0 : (int)(100L * progress.Processed / progress.Total);
        SetStatus($"Exporting… {percent}%", $"{progress.Processed:N0} of {Count(progress.Total, "item")} · {progress.Folder}");
    }

    void IExportObserver.StoreNotClosed(string message)
    {
        _storeNotClosed = true;
        lock (_errors)
        {
            _errors.Insert(0, message); // Shown first, so a long list cannot hide it.
        }
    }

    private void SetExporting(bool exporting)
    {
        Progress.IsIndeterminate = true;
        Taskbar.ProgressState = exporting ? TaskbarItemProgressState.Indeterminate : TaskbarItemProgressState.None;
        Inputs.IsEnabled = !exporting;
        ExportButton.Visibility = exporting ? Visibility.Collapsed : Visibility.Visible;
        CancelButton.Visibility = exporting ? Visibility.Visible : Visibility.Collapsed;
        CancelButton.IsEnabled = exporting;
        _buttonsSwapped = Stopwatch.GetTimestamp();
        SelectionChanged();
        Progress.Visibility = exporting ? Visibility.Visible : Visibility.Collapsed;
        StatusPanel.Visibility = Visibility.Visible;
        OpenFolder.Visibility = !exporting && _exported > 0 ? Visibility.Visible : Visibility.Collapsed;

        lock (_errors)
        {
            // Laying out thousands of lines would freeze the window.
            var hidden = _errors.Count - MaxErrorsShown;
            ErrorList.Text = string.Join(Environment.NewLine, _errors.Take(MaxErrorsShown)) +
                (hidden > 0 ? $"{Environment.NewLine}…and {hidden:N0} more. To list them all, run PSTExporterApp.exe with --include all." : "");
        }

        ErrorList.Visibility = !exporting && ErrorList.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    // Also announces the change to screen readers, so it is not used for frequent progress updates.
    private void ShowStatus(string title, string detail)
    {
        SetStatus(title, detail);
        UIElementAutomationPeer.CreatePeerForElement(StatusTitle)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
    }

    private void SetStatus(string title, string detail)
    {
        StatusTitle.Text = title;
        StatusDetail.Text = detail;
        StatusDetail.Visibility = detail.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    // For example "5 emails, 2 contacts and 1 calendar item".
    private static string Describe(ExportResult result, ItemKinds kinds)
    {
        var parts = new List<string>();
        if (kinds.HasFlag(ItemKinds.Emails))
        {
            parts.Add(Count(result.Emails, "email"));
        }

        if (kinds.HasFlag(ItemKinds.Contacts))
        {
            parts.Add(Count(result.Contacts, "contact"));
        }

        if (kinds.HasFlag(ItemKinds.Calendar))
        {
            parts.Add(Count(result.CalendarItems, "calendar item"));
        }

        return parts.Count == 1 ? parts[0] : $"{string.Join(", ", parts[..^1])} and {parts[^1]}";
    }

    private static string Count(int count, string noun) => $"{count:N0} {noun}{(count == 1 ? "" : "s")}";

    private void OnCancel(object sender, RoutedEventArgs e)
    {
        if (!ButtonsJustSwapped)
        {
            RequestCancel();
        }
    }

    private void RequestCancel()
    {
        _export?.Cancel();
        CancelButton.IsEnabled = false;
        ShowStatus("Cancelling…", _opening || _waiting ? CloseDialogs : "");
    }

    private void OnOpenFolder(object sender, RoutedEventArgs e)
    {
        // Without the backslash, Windows would run a program of the same name beside the folder, such as archive.exe.
        var folder = Path.EndsInDirectorySeparator(_exportedTo) ? _exportedTo : _exportedTo + Path.DirectorySeparatorChar;
        try
        {
            Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true });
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

    [DllImport("user32.dll")]
    private static extern uint GetDoubleClickTime();
}
