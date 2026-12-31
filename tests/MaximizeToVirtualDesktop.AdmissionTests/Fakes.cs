// Test-only adapters: execute the production monitor without Windows or COM.
// They do NOT validate P/Invoke signatures, real WinEvent ordering, or Explorer.
global using System.Windows.Forms;
global using Environment = MaximizeToVirtualDesktop.TestEnvironment;
using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;

namespace System.Windows.Forms
{
    internal sealed class Control
    {
        private readonly Queue<Action> _queue = new();
        public bool IsDisposed { get; set; }
        public bool IsHandleCreated { get; set; } = true;
        public void BeginInvoke(Action action) => _queue.Enqueue(action);
        public void Drain() { while (_queue.TryDequeue(out var action)) action(); }
        public int Pending => _queue.Count;
    }
    internal sealed class Timer : IDisposable
    {
        private static readonly List<Timer> Timers = new();
        private bool _enabled;
        private long _dueAt;
        private int _interval;
        public int Interval
        {
            get => _interval;
            set
            {
                if (_interval == value) return;
                _interval = value;
                if (_enabled) _dueAt = TestEnvironment.TickCount64 + value;
            }
        }
        public event EventHandler? Tick;
        public Timer() => Timers.Add(this);
        public void Start() { _enabled = true; _dueAt = TestEnvironment.TickCount64 + Interval; }
        public void Stop() => _enabled = false;
        public void Dispose() { Stop(); Timers.Remove(this); }
        public static int LastInterval => Timers.Count > 0 ? Timers[^1].Interval : -1;
        public bool Enabled => _enabled;
        public static bool Running => Timers[^1].Enabled;
        public static long NextTick => Timers[^1]._dueAt;
        public static void FireAll()
        {
            foreach (var timer in Timers.ToArray())
            {
                if (!timer._enabled) continue;
                timer._dueAt = TestEnvironment.TickCount64 + timer.Interval;
                timer.Tick?.Invoke(timer, EventArgs.Empty);
            }
        }
    }
}
namespace MaximizeToVirtualDesktop
{
    // The linked monitor and the fake WinEvent source use the same clock.
    internal static class TestEnvironment
    {
        public const int ProcessId = 1;
        public static long TickCount64 { get; set; }
    }
    internal sealed class AppSettings { public bool InvertShiftClick { get; set; } = true; }
    internal sealed record TrackingEntry(WindowIdentity Identity, Guid TempDesktopId)
    { public IntPtr Hwnd => Identity.Hwnd; }
    internal sealed class FullScreenTracker
    {
        public sealed class EntryStore(Action? started) : Dictionary<IntPtr, TrackingEntry>
        {
            public new TrackingEntry this[IntPtr hwnd]
            {
                get => base[hwnd];
                set
                {
                    bool first = Count == 0;
                    base[hwnd] = value;
                    if (first) started?.Invoke();
                }
            }
        }
        public readonly EntryStore Entries;
        public FullScreenTracker(Action? started = null) => Entries = new(started);
        public int Count => Entries.Count;
        public TrackingEntry? Get(IntPtr hwnd) => Entries.GetValueOrDefault(hwnd);
        public bool IsTracked(IntPtr hwnd) => Entries.ContainsKey(hwnd);
        public IReadOnlyList<TrackingEntry> GetAll() => Entries.Values.ToArray();
    }
    internal sealed class FullScreenManager
    {
        public bool IsBusy { get; set; }
        public NormalMaximizeIntent NormalClicks { get; } = new();
        public readonly List<IntPtr> Maximized = new(), Restored = new(), Destroyed = new();
        public readonly List<IntPtr> Hidden = new();
        public event Action<bool>? LifecycleChecksChanged;
        public bool NeedsLifecycleChecks { get; private set; }
        public void SetLifecycleChecks(bool needed)
        {
            NeedsLifecycleChecks = needed;
            LifecycleChecksChanged?.Invoke(needed);
        }
        private TrackingEntry? _pendingHiddenCleanup;
        public TrackingEntry? PendingHiddenCleanup
        {
            get => _pendingHiddenCleanup;
            set
            {
                _pendingHiddenCleanup = value;
                if (value != null && !NeedsLifecycleChecks) SetLifecycleChecks(true);
            }
        }
        public bool HasPendingCleanup => PendingHiddenCleanup != null;
        public TrackingEntry? PendingMaximize { get; set; }
        public bool IsMaximizePending(TrackingEntry entry) => ReferenceEquals(entry, PendingMaximize);
        public void CancelMaximize(TrackingEntry entry)
        {
            if (IsMaximizePending(entry)) PendingMaximize = null;
        }
        public int CleanupScans { get; private set; }
        public int HiddenChecks { get; private set; }
        public void MaximizeToDesktop(IntPtr hwnd) => Maximized.Add(hwnd);
        public void RestoreObserved(TrackingEntry entry) => Restored.Add(entry.Hwnd);
        public void HandleWindowDestroyed(IntPtr hwnd) => Destroyed.Add(hwnd);
        public void CancelHiddenCleanup(TrackingEntry entry)
        {
            if (ReferenceEquals(PendingHiddenCleanup, entry)) PendingHiddenCleanup = null;
        }
        public bool IsHiddenCandidate(TrackingEntry entry, ref Guid? currentDuringScan)
        {
            HiddenChecks++;
            return NativeMethods.MatchesWindow(entry.Identity) && !NativeMethods.IsWindowVisible(entry.Hwnd);
        }
        public void HandleWindowHidden(IntPtr hwnd) => Hidden.Add(hwnd);
        public void RetryPendingCleanup(long scanStart)
        {
            CleanupScans++;
            Guid? current = null;
            if (PendingHiddenCleanup is { } pending && IsHiddenCandidate(pending, ref current))
                HandleWindowHidden(pending.Hwnd);
        }
    }
}
namespace MaximizeToVirtualDesktop.Interop
{
    internal static class NativeMethods
    {
        internal const uint EVENT_SYSTEM_FOREGROUND = 3;
        internal const uint EVENT_SYSTEM_MOVESIZESTART = 10, EVENT_SYSTEM_MOVESIZEEND = 11;
        internal const uint EVENT_OBJECT_DESTROY = 0x8001, EVENT_OBJECT_SHOW = 0x8002;
        internal const uint EVENT_OBJECT_HIDE = 0x8003, EVENT_OBJECT_LOCATIONCHANGE = 0x800B;
        internal const uint EVENT_OBJECT_CLOAKED = 0x8017, EVENT_OBJECT_UNCLOAKED = 0x8018;
        internal const int OBJID_WINDOW = 0, VK_SHIFT = 16, VK_LBUTTON = 1, SW_MAXIMIZE = 3;
        internal const uint WINEVENT_OUTOFCONTEXT = 0;
        internal delegate void WinEventProc(IntPtr hook, uint type, IntPtr hwnd,
            int idObject, int idChild, uint thread, uint time);
        private static readonly Dictionary<IntPtr, (uint First, uint Last, WinEventProc Proc)> Hooks = new();
        private static int _handle;
        internal static readonly Dictionary<IntPtr, AutomaticMaximizeSnapshot> Windows = new();
        internal static IntPtr Foreground;
        internal static bool LeftDown, ShiftDown, Moving;
        internal static int ForegroundReads, Snapshots;
        internal struct WINDOWPLACEMENT
        { public uint showCmd; public static WINDOWPLACEMENT Default => default; }
        internal static IntPtr SetWinEventHook(uint first, uint last, IntPtr module,
            WinEventProc proc, uint pid, uint tid, uint flags)
        { var handle = (IntPtr)(++_handle); Hooks[handle] = (first, last, proc); return handle; }
        internal static bool UnhookWinEvent(IntPtr handle) => Hooks.Remove(handle);
        internal static void Fire(uint type, IntPtr hwnd)
        {
            foreach (var pair in Hooks.ToArray())
                if (type >= pair.Value.First && type <= pair.Value.Last)
                    pair.Value.Proc(pair.Key, type, hwnd, 0, 0, 0, unchecked((uint)Environment.TickCount64));
        }
        internal static IntPtr GetForegroundWindow() { ForegroundReads++; return Foreground; }
        internal static WindowIdentity ReadWindowIdentity(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var value) ? value.Window : default;
        internal static bool MatchesWindow(WindowIdentity window)
            => window.IsValid && ReadWindowIdentity(window.Hwnd) == window;
        internal static bool IsTopLevelWindow(IntPtr hwnd) => Windows.ContainsKey(hwnd);
        internal static bool IsForegroundRoot(IntPtr hwnd) => hwnd != IntPtr.Zero && Foreground == hwnd;
        internal static bool IsMoveSizeActive(WindowIdentity window) => Moving;
        internal static int ShiftReads;
        internal static short GetAsyncKeyState(int key)
        {
            if (key == VK_SHIFT) ShiftReads++;
            return (short)((key == VK_LBUTTON ? LeftDown : ShiftDown) ? short.MinValue : 0);
        }
        internal static bool GetWindowPlacement(IntPtr hwnd, ref WINDOWPLACEMENT placement)
        {
            if (!Windows.TryGetValue(hwnd, out var value)) return false;
            placement.showCmd = value.Maximized ? 3u : 1u;
            return true;
        }
        internal static bool IsWindowVisible(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var value) && value.Reason != "hidden";
        internal static AutomaticMaximizeSnapshot ReadAutomaticMaximizeSnapshot(WindowIdentity window,
            bool validatedRoot = false)
        {
            Snapshots++;
            if (!MatchesWindow(window)) return new(window, false, false, "invalid-identity");
            var sample = Windows[window.Hwnd];
            return window.Hwnd == Foreground ? sample : sample with { Eligible = false, Reason = "not-foreground" };
        }
        internal static void Reset()
        {
            Windows.Clear();
            Foreground = IntPtr.Zero;
            LeftDown = ShiftDown = Moving = false;
            ForegroundReads = Snapshots = 0;
        }
    }
}
