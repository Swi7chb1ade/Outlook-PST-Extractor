using System.Runtime.InteropServices;

namespace PstExtractor.Core;

/// <summary>Stops Windows going to sleep by itself until disposed. Create and dispose it on the same thread.</summary>
internal sealed class KeepAwake : IDisposable
{
    private const uint Continuous = 0x80000000;
    private const uint SystemRequired = 0x00000001;

    public KeepAwake() => SetThreadExecutionState(Continuous | SystemRequired);

    public void Dispose() => SetThreadExecutionState(Continuous);

    [DllImport("kernel32.dll")]
    private static extern uint SetThreadExecutionState(uint flags);
}
