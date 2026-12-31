// These tests execute the production manager/tracker with deterministic platform fakes.
// They do not validate Win32 message ordering, Shell behavior, or COM ABI compatibility.
global using Marshal = MaximizeToVirtualDesktop.FakeMarshal;
using MaximizeToVirtualDesktop.Interop;

namespace System.Windows.Forms
{
    internal sealed class Timer : IDisposable
    {
        internal static readonly List<Timer> Running = new();
        internal int Interval { get; set; }
        internal event EventHandler? Tick;
        internal void Start() => Running.Add(this);
        public void Dispose() => Running.Remove(this);
        // Allow delivery of a tick queued before disposal.
        internal void Fire() => Tick?.Invoke(this, EventArgs.Empty);
    }
}

namespace MaximizeToVirtualDesktop
{
    internal static class FakeMarshal
    {
        internal static int Releases;
        public static int ReleaseComObject(object value) => ++Releases;
    }
    internal static class NotificationOverlay
    {
        public static void ShowNotification(string title, string text = "", IntPtr hwnd = default) { }
    }
    internal static class TrackerPersistence
    {
        internal sealed record PersistedEntry(Guid TempDesktopId, string? ProcessName, DateTime CreatedAt);
        public static List<PersistedEntry> Saved = new();
        public static int Saves;
        public static void Save(List<PersistedEntry> entries) { Saves++; Saved = entries.ToList(); }
        public static void Delete() { Saves = 0; Saved.Clear(); }
    }
    internal sealed class FakeDesktop(Guid id) : IVirtualDesktop { public Guid Id { get; } = id; }

    internal sealed class VirtualDesktopService
    {
        public Guid Current;
        public bool RemoveSucceeds = true, MoveSucceeds = true, SwitchSucceeds = true;
        public int RemoveCalls, MoveCalls, DesktopReads;
        public readonly HashSet<Guid> Desktops = new();
        public Action? DuringRemove, DuringLookup, DuringRead, DuringSwitch, AfterMove;
        public bool CurrentUnavailable;
        public Guid? GetCurrentDesktopId() { DesktopReads++; return CurrentUnavailable ? null : Current; }
        public Guid? GetDesktopIdForWindow(IntPtr hwnd)
        {
            DesktopReads++;
            DuringRead?.Invoke();
            return NativeMethods.Windows.TryGetValue(hwnd, out var w) ? w.Desktop : null;
        }
        public (IVirtualDesktop? desktop, Guid? id) CreateDesktop()
        {
            var id = Guid.NewGuid(); Desktops.Add(id); return (new FakeDesktop(id), id);
        }
        public IVirtualDesktop? FindDesktop(Guid id)
            => Desktops.Contains(id) ? new FakeDesktop(id) : null;
        public bool SetDesktopName(IVirtualDesktop desktop, string name) => true;
        public bool MoveWindowToDesktop(IntPtr hwnd, IVirtualDesktop desktop)
        {
            MoveCalls++;
            if (!MoveSucceeds || !NativeMethods.Windows.TryGetValue(hwnd, out var w)) return false;
            w.Desktop = ((FakeDesktop)desktop).Id;
            AfterMove?.Invoke();
            return true;
        }
        public bool? LastSwitchAnimated { get; private set; }
        public int SwitchCalls;
        public bool SwitchToDesktop(IVirtualDesktop desktop, bool animate)
        {
            SwitchCalls++;
            LastSwitchAnimated = animate;
            if (!SwitchSucceeds) return false;
            Current = ((FakeDesktop)desktop).Id;
            DuringSwitch?.Invoke();
            return true;
        }
        public bool RemoveDesktop(IVirtualDesktop desktop)
            => RemoveDesktop(((FakeDesktop)desktop).Id, Current, out _);
        public bool RemoveDesktop(Guid id, Guid preferred, out Guid? currentBefore, Func<bool>? canRemove = null,
            Func<IVirtualDesktop, bool>? switchBack = null)
        {
            currentBefore = Current;
            DuringLookup?.Invoke();
            var fallback = DesktopCleanupPolicy.SelectFallback(Desktops.ToArray(), id, preferred, Current);
            if (switchBack != null && currentBefore == id && fallback != null)
            {
                if (Current != id || (canRemove != null && !canRemove())
                    || !switchBack(new FakeDesktop(fallback.Value))) return false;
            }
            if (canRemove != null && !canRemove()) return false;
            RemoveCalls++;
            DuringRemove?.Invoke();
            if (!RemoveSucceeds) return false;
            if (!Desktops.Contains(id)) return true;
            if (fallback == null) return false;
            Desktops.Remove(id);
            if (Current == id) Current = fallback.Value;
            foreach (var window in NativeMethods.Windows.Values)
                if (window.Desktop == id) window.Desktop = fallback.Value;
            return true;
        }
        public bool? WindowPinned = false;
        public bool AppPinned;
        public int PinWrites;
        public int PinReconnects;
        public bool? PinAfterReconnect;
        public bool ReconnectPinService()
        {
            PinReconnects++;
            WindowPinned = PinAfterReconnect;
            return WindowPinned.HasValue;
        }
        public bool? IsWindowPinned(IntPtr hwnd, bool includeApp = false)
            => includeApp && AppPinned ? true : WindowPinned;
        public bool PinWindow(IntPtr hwnd) { PinWrites++; WindowPinned = true; return true; }
        public bool UnpinWindow(IntPtr hwnd) { PinWrites++; WindowPinned = false; return true; }
    }
}

namespace MaximizeToVirtualDesktop.Interop
{
    internal interface IVirtualDesktop { }
    internal static class NativeMethods
    {
        internal sealed class Window
        {
            public int ProcessId = 100;
            public uint ThreadId = 200;
            public bool Visible = true, Minimized, Moving, Elevated, PlacementUnavailable;
            public bool CloakKnown = true;
            public uint Cloak;
            public bool PlacementRejected;
            public bool? TransitionsDisabled = false;
            public Guid Desktop;
            public WINDOWPLACEMENT Placement = new() { showCmd = SW_MAXIMIZE };
        }
        public static readonly Dictionary<IntPtr, Window> Windows = new();
        public static int PlacementWrites, ShowCalls, ForegroundWrites, TransitionWrites;
        public static Action? DuringShow;
        public static bool MouseDown;
        public static IntPtr Foreground;
        public const int VK_LBUTTON = 1, SW_MAXIMIZE = 3;
        public const uint MOD_ALT = 1, MOD_CONTROL = 2, MOD_SHIFT = 4;
        public const uint VK_X = 0x58, VK_P = 0x50;
        public const uint SW_SHOWNORMAL = 1;
        public const int SW_SHOWNOACTIVATE = 4;
        public record struct RECT(int Left, int Top, int Right, int Bottom);
        public struct WINDOWPLACEMENT
        {
            public uint showCmd;
            public RECT rcNormalPosition;
            public static WINDOWPLACEMENT Default => new();
        }
        public static void Reset()
        {
            Windows.Clear();
            PlacementWrites = ShowCalls = ForegroundWrites = FakeMarshal.Releases = 0;
            TransitionWrites = 0;
            DuringShow = null;
            MouseDown = false;
            Foreground = 0;
            System.Windows.Forms.Timer.Running.Clear();
        }
        public static bool IsWindow(IntPtr hwnd) => Windows.ContainsKey(hwnd);
        public static WindowIdentity ReadWindowIdentity(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var w)
                ? new(hwnd, w.ProcessId, w.ThreadId) : default;
        public static bool MatchesWindow(WindowIdentity window)
            => window.IsValid && ReadWindowIdentity(window.Hwnd) == window;
        public static bool IsMoveSizeActive(WindowIdentity window)
            => Windows.TryGetValue(window.Hwnd, out var w) && w.Moving;
        public static short GetAsyncKeyState(int key) => MouseDown ? unchecked((short)0x8000) : (short)0;
        public static IntPtr GetForegroundWindow() => Foreground != 0 ? Foreground : Windows.Keys.FirstOrDefault();
        public static bool IsForegroundRoot(IntPtr hwnd) => GetForegroundWindow() == hwnd;
        public static bool GetWindowPlacement(IntPtr hwnd, ref WINDOWPLACEMENT placement)
        {
            if (!Windows.TryGetValue(hwnd, out var w) || w.PlacementUnavailable) return false;
            placement = w.Placement; return true;
        }
        public static bool SetWindowPlacement(IntPtr hwnd, ref WINDOWPLACEMENT placement)
        {
            PlacementWrites++;
            if (!Windows.TryGetValue(hwnd, out var w) || w.PlacementRejected) return false;
            w.Placement = placement;
            if (placement.showCmd == SW_SHOWNOACTIVATE) w.Placement.showCmd = SW_SHOWNORMAL;
            return true;
        }
        public static bool ShowWindow(IntPtr hwnd, int command)
        {
            ShowCalls++;
            Windows[hwnd].Placement.showCmd = (uint)command;
            DuringShow?.Invoke();
            return true;
        }
        public static bool? GetTransitionsDisabled(IntPtr hwnd) => Windows[hwnd].TransitionsDisabled;
        public static bool SetTransitionsDisabled(IntPtr hwnd, bool disabled)
        {
            TransitionWrites++;
            Windows[hwnd].TransitionsDisabled = disabled;
            return true;
        }
        public static bool SetForegroundWindow(IntPtr hwnd) { ForegroundWrites++; Foreground = hwnd; return true; }
        public static bool IsWindowVisible(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var w) && w.Visible;
        public static bool IsIconic(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var w) && w.Minimized;
        public static bool TryGetCloakFlags(IntPtr hwnd, out uint flags)
        {
            flags = 0;
            if (!Windows.TryGetValue(hwnd, out var w)) return false;
            flags = w.Cloak; return w.CloakKnown;
        }
        public static bool IsWindowElevated(IntPtr hwnd) => Windows[hwnd].Elevated;
        public static uint GetWindowThreadProcessId(IntPtr hwnd, out int pid)
        { var id = ReadWindowIdentity(hwnd); pid = id.ProcessId; return id.ThreadId; }
    }
}
