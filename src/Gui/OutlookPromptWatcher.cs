using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Threading;

namespace PstExtractor.Gui;

/// <summary>
/// Brings Outlook's password dialog to the front, since it often opens behind other windows.
/// Dialogs that were already open are left alone.
/// </summary>
internal sealed class OutlookPromptWatcher : IDisposable
{
    private const string DialogClass = "#32770";
    private readonly HashSet<nint> _seen = [.. OutlookDialogs()];
    private readonly DispatcherTimer _timer = new() { Interval = TimeSpan.FromMilliseconds(400) };

    public OutlookPromptWatcher()
    {
        _timer.Tick += (_, _) =>
        {
            foreach (var dialog in OutlookDialogs().Where(_seen.Add))
            {
                SetForegroundWindow(dialog);
            }
        };
        _timer.Start();
    }

    public void Dispose() => _timer.Stop();

    private static List<nint> OutlookDialogs()
    {
        var outlook = new HashSet<uint>();
        foreach (var process in Process.GetProcessesByName("OUTLOOK"))
        {
            outlook.Add((uint)process.Id);
            process.Dispose();
        }

        var dialogs = new List<nint>();
        EnumWindows((window, _) =>
        {
            var name = new StringBuilder(16);
            GetWindowThreadProcessId(window, out var processId);
            if (outlook.Contains(processId) && IsWindowVisible(window) &&
                GetClassName(window, name, name.Capacity) > 0 && name.ToString() == DialogClass)
            {
                dialogs.Add(window);
            }

            return true;
        }, 0);
        return dialogs;
    }

    private delegate bool EnumWindowsCallback(nint window, nint parameter);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsCallback callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint window, out uint processId);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(nint window);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(nint window, StringBuilder name, int maxCount);

    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(nint window);
}
