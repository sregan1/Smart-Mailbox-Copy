using System.Runtime.InteropServices;

namespace SmartMailboxCopy;

/// <summary>Stops Windows from going to sleep while a copy runs (the screen may still turn off). Does nothing on other systems.</summary>
internal sealed class KeepAwake : IDisposable
{
    private const uint Continuous = 0x80000000, SystemRequired = 0x00000001;
    [DllImport("kernel32.dll")] private static extern uint SetThreadExecutionState(uint flags);

    private readonly ManualResetEventSlim _done = new();
    private readonly Thread? _thread;

    public KeepAwake()
    {
        if (!OperatingSystem.IsWindows()) return;
        // the state belongs to the thread that set it, so one thread holds it for as long as the copy lasts
        _thread = new Thread(() =>
        {
            SetThreadExecutionState(Continuous | SystemRequired);
            _done.Wait();
            SetThreadExecutionState(Continuous);
        }) { IsBackground = true, Name = "keep-awake" };
        _thread.Start();
    }

    public void Dispose() { _done.Set(); _thread?.Join(TimeSpan.FromSeconds(2)); _done.Dispose(); }
}
