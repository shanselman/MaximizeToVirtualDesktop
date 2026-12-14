using System.Diagnostics;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed class WindowMonitor : IDisposable
{
    private readonly FullScreenManager _manager;
    private readonly FullScreenTracker _tracker;
    private readonly Control _syncControl;
    private readonly AppSettings _settings;
    private readonly NativeMethods.WinEventProc _callback;
    private readonly List<IntPtr> _hooks = new();
    private readonly HashSet<IntPtr> _moving = new();
    private readonly Dictionary<IntPtr, long> _pendingMaximize = new();
    private readonly Dictionary<IntPtr, long> _pendingRestore = new();
    private readonly Dictionary<IntPtr, long> _pendingHide = new();
    private readonly System.Windows.Forms.Timer _timer = new() { Interval = 50 };
    private bool _disposed;

    public WindowMonitor(FullScreenManager manager, FullScreenTracker tracker, Control syncControl, AppSettings settings)
    {
        _manager = manager;
        _tracker = tracker;
        _syncControl = syncControl;
        _settings = settings;
        _callback = OnEvent;
        _timer.Tick += (_, _) => ProcessPending();
    }

    public void Start()
    {
        if (_hooks.Count != 0) return;
        Hook(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, NativeMethods.EVENT_OBJECT_LOCATIONCHANGE);
        Hook(NativeMethods.EVENT_SYSTEM_MOVESIZESTART, NativeMethods.EVENT_SYSTEM_MOVESIZEEND);
        Hook(NativeMethods.EVENT_OBJECT_DESTROY, NativeMethods.EVENT_OBJECT_DESTROY);
        Hook(NativeMethods.EVENT_OBJECT_HIDE, NativeMethods.EVENT_OBJECT_HIDE);
    }

    private void Hook(uint first, uint last)
    {
        var hook = NativeMethods.SetWinEventHook(first, last, IntPtr.Zero, _callback,
            0, 0, NativeMethods.WINEVENT_OUTOFCONTEXT);
        if (hook == IntPtr.Zero) Trace.WriteLine($"WindowMonitor: Hook failed for {first}.");
        else _hooks.Add(hook);
    }

    private void OnEvent(IntPtr hook, uint type, IntPtr hwnd, int idObject, int idChild,
        uint threadId, uint timestamp)
    {
        if (_disposed || hwnd == IntPtr.Zero || idObject != NativeMethods.OBJID_WINDOW
            || idChild != 0 || !_syncControl.IsHandleCreated) return;
        var entry = _tracker.Get(hwnd);
        bool shift = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;
        bool trigger = _settings.InvertShiftClick != shift;
        if (type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE && entry == null
            && (!trigger || _manager.IsBusy || !IsMaximized(hwnd))) return;
        try
        {
            _syncControl.BeginInvoke(() =>
            {
                if (!_disposed) ProcessEvent(type, hwnd, entry, trigger);
            });
        }
        catch (InvalidOperationException) { /* The UI handle was destroyed. */ }
    }

    private static bool IsMaximized(IntPtr hwnd)
    {
        var placement = NativeMethods.WINDOWPLACEMENT.Default;
        return NativeMethods.GetWindowPlacement(hwnd, ref placement)
            && placement.showCmd == NativeMethods.SW_MAXIMIZE;
    }

    private void ProcessEvent(uint type, IntPtr hwnd, TrackingEntry? entry, bool trigger)
    {
        switch (type)
        {
            case NativeMethods.EVENT_SYSTEM_MOVESIZESTART:
                _moving.Add(hwnd);
                return;
            case NativeMethods.EVENT_SYSTEM_MOVESIZEEND:
                _moving.Remove(hwnd);
                if (entry != null) _pendingRestore[hwnd] = Environment.TickCount64 + 100;
                break;
            case NativeMethods.EVENT_OBJECT_DESTROY:
                _moving.Remove(hwnd);
                _pendingHide.Remove(hwnd);
                _pendingMaximize.Remove(hwnd);
                _pendingRestore.Remove(hwnd);
                _manager.HandleWindowDestroyed(hwnd, entry);
                break;
            case NativeMethods.EVENT_OBJECT_HIDE:
                _pendingMaximize.Remove(hwnd);
                if (entry != null) _pendingHide[hwnd] = Environment.TickCount64 + 300;
                break;
            case NativeMethods.EVENT_OBJECT_LOCATIONCHANGE:
                if (!ReferenceEquals(entry, _tracker.Get(hwnd))) return;
                if (entry != null)
                    _pendingRestore[hwnd] = Environment.TickCount64 + 100;
                else if (trigger)
                    _pendingMaximize.TryAdd(hwnd, Environment.TickCount64 + 50);
                break;
        }
        if (_pendingHide.Count + _pendingMaximize.Count + _pendingRestore.Count != 0)
            _timer.Start();
    }

    private void ProcessPending()
    {
        if (_manager.IsBusy) return;
        ProcessDue(_pendingHide, hwnd =>
        {
            if (NativeMethods.IsWindowVisible(hwnd)) return;
            _manager.Restore(hwnd);
            if (_tracker.IsTracked(hwnd)) _pendingHide[hwnd] = Environment.TickCount64 + 5000;
        });
        ProcessDue(_pendingRestore, hwnd =>
        {
            var placement = NativeMethods.WINDOWPLACEMENT.Default;
            if (NativeMethods.IsWindowVisible(hwnd) && NativeMethods.GetWindowPlacement(hwnd, ref placement)
                && placement.showCmd != NativeMethods.SW_MAXIMIZE)
                _manager.Restore(hwnd);
        });
        ProcessDue(_pendingMaximize, hwnd =>
        {
            if (!_tracker.IsTracked(hwnd) && NativeMethods.IsWindowVisible(hwnd) && IsMaximized(hwnd))
                _manager.Toggle(hwnd);
        });
        if (_pendingHide.Count + _pendingMaximize.Count + _pendingRestore.Count == 0)
            _timer.Stop();
    }

    private void ProcessDue(Dictionary<IntPtr, long> pending, Action<IntPtr> action)
    {
        long now = Environment.TickCount64;
        foreach (var (hwnd, due) in pending.ToArray())
        {
            if (_manager.IsBusy) return;
            if (now < due || _moving.Contains(hwnd)) continue;
            pending.Remove(hwnd);
            action(hwnd);
        }
    }

    public void Dispose()
    {
        _disposed = true;
        foreach (var hook in _hooks) NativeMethods.UnhookWinEvent(hook);
        _hooks.Clear();
        _timer.Dispose();
    }
}
