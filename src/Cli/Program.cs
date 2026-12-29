using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using PstExtractor.Core;

namespace PSTExporterApp;

internal static class Program
{
    private const int ExitFailed = 1;
    private const int ExitPartial = 2;
    private static readonly TimeSpan CloseTimeout = TimeSpan.FromSeconds(4);

    [STAThread]
    private static int Main(string[] args)
    {
        // Show names in any language. Redirected output keeps the encoding its reader expects.
        if (Console.IsOutputRedirected || Console.IsErrorRedirected)
        {
            return Run(args, () => { });
        }

        var originalEncoding = Console.OutputEncoding;
        try
        {
            Console.OutputEncoding = new UTF8Encoding(false);
            return Run(args, () => Console.OutputEncoding = originalEncoding);
        }
        finally
        {
            Console.OutputEncoding = originalEncoding;
        }
    }

    private static int Run(string[] args, Action restoreConsole)
    {
        if (HasHelpArgument(args))
        {
            PrintUsage();
            return 0;
        }

        if (!TryParse(args, out var paths, out var kinds))
        {
            PrintUsage();
            return ExitFailed;
        }

        string pstPath;
        string outputPath;
        try
        {
            pstPath = Path.GetFullPath(paths[0]);
            outputPath = Path.GetFullPath(paths[1]);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            Console.Error.WriteLine($"Invalid path: {ex.Message}");
            return ExitFailed;
        }

        if (!File.Exists(pstPath))
        {
            Console.Error.WriteLine($"PST file not found: {pstPath}");
            return ExitFailed;
        }

        Console.WriteLine("Opening PST in Outlook...");
        if (PstPassword.Detect(pstPath) != PasswordState.None)
        {
            Console.WriteLine("If the PST is password protected, Outlook may show a password prompt.");
            Console.WriteLine("If you do not see it, check behind other windows and complete it to continue.");
        }

        Console.WriteLine();

        // Ctrl+C stops the export cleanly so the PST is closed in Outlook. A second one quits at once.
        var cancellation = new CancellationTokenSource();
        using var observer = new ConsoleObserver();
        Console.CancelKeyPress += (_, e) =>
        {
            if (cancellation.IsCancellationRequested)
            {
                restoreConsole();
                return;
            }

            e.Cancel = true;
            observer.Cancelling();
            cancellation.Cancel();
        };

        // Closing the console window stops it cleanly too, if Outlook answers in the few seconds Windows allows.
        var stopped = new ManualResetEventSlim();
        using var closing = PosixSignalRegistration.Create(PosixSignal.SIGHUP, _ =>
        {
            cancellation.Cancel();
            stopped.Wait(CloseTimeout);
        });

        ExportResult result;
        try
        {
            try
            {
                result = PstExporter.Export(pstPath, outputPath, kinds, observer, cancellation.Token);
            }
            finally
            {
                stopped.Set();
            }

            observer.EndProgress();
        }
        catch (Exception ex)
        {
            observer.EndProgress();
            Console.Error.WriteLine(ex is OperationCanceledException || cancellation.IsCancellationRequested
                ? "Export cancelled. Items already exported were kept."
                : ex.GetBaseException().Message);
            return ExitFailed;
        }

        if (kinds.HasFlag(ItemKinds.Emails))
        {
            Console.WriteLine($"Exported {result.Emails} mail item(s) to {outputPath}");
        }

        if (kinds.HasFlag(ItemKinds.Contacts))
        {
            Console.WriteLine($"Exported {result.Contacts} contact(s) to {outputPath}");
        }

        if (kinds.HasFlag(ItemKinds.Calendar))
        {
            Console.WriteLine($"Exported {result.CalendarItems} calendar item(s) to {outputPath}");
        }

        if (result.Skipped > 0)
        {
            Console.WriteLine($"Skipped {result.Skipped} {(kinds == ItemKinds.Emails ? "non-mail" : "other")} item(s).");
        }

        if (result.Failed > 0)
        {
            Console.Error.WriteLine($"Failed to export {result.Failed} item(s) or folder(s). See the errors above.");
            return ExitPartial;
        }

        return 0;
    }

    // Only emails are exported unless asked, so scripts written for earlier versions get the same output.
    private static bool TryParse(string[] args, out List<string> paths, out ItemKinds kinds)
    {
        paths = [];
        kinds = ItemKinds.None;

        for (var i = 0; i < args.Length; i++)
        {
            if (!string.Equals(args[i], "--include", StringComparison.OrdinalIgnoreCase))
            {
                // Word processors turn a double hyphen into a long dash.
                if (args[i].StartsWith('-') || args[i].StartsWith('\u2013') || args[i].StartsWith('\u2014'))
                {
                    Console.Error.WriteLine($@"Unknown option: {args[i]}. For a folder with that name, use .\{args[i]}");
                    return false;
                }

                paths.Add(args[i]);
                continue;
            }

            // PowerShell 7 passes "emails, contacts" as separate arguments, each but the last ending in a comma.
            var list = "";
            do
            {
                list += ++i < args.Length ? args[i] : "";
            }
            while (i < args.Length && list.EndsWith(','));

            if (!TryParseKinds(list, out var listed))
            {
                Console.Error.WriteLine("--include needs a list such as emails,contacts,calendar or all.");
                return false;
            }

            kinds |= listed;
        }

        if (kinds == ItemKinds.None)
        {
            kinds = ItemKinds.Emails;
        }

        // Windows PowerShell turns "emails, contacts" into separate arguments with no commas.
        if (paths.Count > 2)
        {
            Console.Error.WriteLine($"Unexpected argument: {paths[2]}. Put quotes around paths with spaces, and write the --include list without spaces, for example emails,contacts.");
        }

        return paths.Count == 2;
    }

    private static bool TryParseKinds(string list, out ItemKinds kinds)
    {
        kinds = ItemKinds.None;
        foreach (var name in list.Split(',', StringSplitOptions.TrimEntries))
        {
            var kind = name.ToLowerInvariant() switch
            {
                "emails" => ItemKinds.Emails,
                "contacts" => ItemKinds.Contacts,
                "calendar" => ItemKinds.Calendar,
                "all" => ItemKinds.All,
                _ => ItemKinds.None
            };

            if (kind == ItemKinds.None)
            {
                return false;
            }

            kinds |= kind;
        }

        return true;
    }

    private static bool HasHelpArgument(IEnumerable<string> args) =>
        args.Any(arg => string.Equals(arg, "--help", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(arg, "-h", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(arg, "/?", StringComparison.OrdinalIgnoreCase));

    private static void PrintUsage()
    {
        Console.WriteLine("Usage:");
        Console.WriteLine("  PSTExporterApp.exe <path-to-pst> <output-folder> [--include <list>]");
        Console.WriteLine();
        Console.WriteLine("  --include  What to export: emails, contacts, calendar or all.");
        Console.WriteLine("             Separate several with commas. The default is emails.");
        Console.WriteLine();
        Console.WriteLine("Example:");
        Console.WriteLine(@"  PSTExporterApp.exe C:\Mail\archive.pst C:\Exports\archive");
        Console.WriteLine(@"  PSTExporterApp.exe C:\Mail\archive.pst C:\Exports\archive --include emails,contacts,calendar");
        Console.WriteLine();
        Console.WriteLine("Requirements:");
        Console.WriteLine("  Microsoft Outlook must be installed on this machine.");
    }

    // Ctrl+C and the timer run on other threads, so every write is made under the lock.
    private sealed class ConsoleObserver : IExportObserver, IDisposable
    {
        private static readonly TimeSpan ProgressInterval = TimeSpan.FromMilliseconds(100);
        private static readonly TimeSpan SlowOutlook = TimeSpan.FromSeconds(10);
        private static readonly TimeSpan WaitCheckInterval = TimeSpan.FromSeconds(1);

        // Keep scripts and log files free of the updating progress line.
        private readonly bool _showProgress = !Console.IsOutputRedirected;
        private readonly Lock _lock = new();
        private readonly Timer _waitTimer;
        private long _lastActivity = Stopwatch.GetTimestamp();
        private long _lastProgress;
        private int _lineLength;
        private bool _waiting;
        private bool _finished;
        private bool _cancelling;

        public ConsoleObserver() => _waitTimer = new Timer(_ =>
        {
            lock (_lock)
            {
                if (!_waiting && !_finished && !_cancelling && Stopwatch.GetElapsedTime(_lastActivity) >= SlowOutlook)
                {
                    _waiting = true;
                    EndLine();
                    Console.Error.WriteLine("Still waiting for Outlook. Check whether it has a dialog or password window open.");
                }
            }
        }, null, WaitCheckInterval, WaitCheckInterval);

        public void Dispose() => _waitTimer.Dispose();

        public void StoreOpened()
        {
            lock (_lock)
            {
                NoteActivity();
            }
        }

        public void Working()
        {
            lock (_lock)
            {
                NoteActivity();
            }
        }

        public void Progress(ExportProgress progress)
        {
            lock (_lock)
            {
                NoteActivity();
                var finished = progress.Processed == progress.Total;
                if (!_showProgress || _cancelling || (!finished && Stopwatch.GetElapsedTime(_lastProgress) < ProgressInterval))
                {
                    return;
                }

                _lastProgress = Stopwatch.GetTimestamp();
                var percent = progress.Total == 0 ? 100 : (int)(100L * progress.Processed / progress.Total);
                var line = $"Exporting... {percent}% ({progress.Processed:N0} of {progress.Total:N0} items)";

                // A line that wraps cannot be redrawn in place.
                var width = Math.Max(1, Console.WindowWidth - 1);
                line = line.Length > width ? line[..width] : line;
                Console.Write($"\r{line.PadRight(Math.Min(_lineLength, width))}");
                _lineLength = line.Length;
            }
        }

        public void Error(string message)
        {
            lock (_lock)
            {
                EndLine();
                Console.Error.WriteLine(message);
            }
        }

        public void StoreNotClosed(string message) => Error(message);

        public void Cancelling()
        {
            lock (_lock)
            {
                _cancelling = true;
                Error("Cancelling... Close any open Outlook dialog or password window. Press Ctrl+C again to quit now, which may leave the PST open in Outlook.");
            }
        }

        public void EndProgress()
        {
            lock (_lock)
            {
                _finished = true;
                EndLine();
            }
        }

        private void NoteActivity()
        {
            _lastActivity = Stopwatch.GetTimestamp();
            _waiting = false;
        }

        private void EndLine()
        {
            if (_lineLength > 0)
            {
                Console.WriteLine();
                _lineLength = 0;
            }
        }
    }
}
