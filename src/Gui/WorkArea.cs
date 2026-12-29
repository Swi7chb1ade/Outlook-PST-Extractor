using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace PstExtractor.Gui;

/// <summary>Finds the part of a window's own screen that the taskbar does not cover.</summary>
internal static class WorkArea
{
    private const uint NearestMonitor = 2;

    /// <summary>The area in WPF units, or null if the window has not been created yet.</summary>
    public static Rect? Of(Window window)
    {
        if (PresentationSource.FromVisual(window) is not HwndSource { CompositionTarget: { } target } source)
        {
            return null;
        }

        var monitor = new MonitorInfo { Size = Marshal.SizeOf<MonitorInfo>() };
        if (!GetMonitorInfo(MonitorFromWindow(source.Handle, NearestMonitor), ref monitor))
        {
            return null;
        }

        var work = monitor.Work;
        return Rect.Transform(new Rect(new Point(work.Left, work.Top), new Point(work.Right, work.Bottom)), target.TransformFromDevice);
    }

    [DllImport("user32.dll")]
    private static extern nint MonitorFromWindow(nint window, uint flags);

    [DllImport("user32.dll", EntryPoint = "GetMonitorInfoW")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetMonitorInfo(nint monitor, ref MonitorInfo info);

    private struct MonitorInfo
    {
        public int Size;
        public NativeRect Monitor;
        public NativeRect Work;
        public uint Flags;
    }

    private struct NativeRect
    {
        public int Left, Top, Right, Bottom;
    }
}
