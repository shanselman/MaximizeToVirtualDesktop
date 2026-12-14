// These tests execute the production manager/tracker with deterministic platform fakes.
// They do not validate Win32 message ordering, Shell behavior, or COM ABI compatibility.
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop
{
    internal sealed class AppSettings { public bool ShowSwitchPopup { get; set; } }
    internal static class NotificationOverlay
    {
        public static void ShowNotification(string title, string text = "", IntPtr hwnd = default) { }
    }
    internal static class TrackerPersistence
    {
        internal sealed record PersistedEntry(Guid TempDesktopId, string? ProcessName, DateTime CreatedAt);
        public static List<PersistedEntry> Saved = new();
        public static void Save(List<PersistedEntry> entries) => Saved = entries.ToList();
        public static void Delete() => Saved.Clear();
    }
    internal sealed class FakeDesktop(Guid id) : IVirtualDesktop { public Guid Id { get; } = id; }

    internal sealed class VirtualDesktopService
    {
        public Guid Current;
        public bool RemoveSucceeds = true;
        public int RemoveCalls, MoveCalls;
        public readonly HashSet<Guid> Desktops = new();
        public Action? DuringLookup, DuringRemove;
        public Guid? GetCurrentDesktopId() => Current;
        public Guid? GetDesktopIdForWindow(IntPtr hwnd)
            => NativeMethods.Windows.TryGetValue(hwnd, out var w) ? w.Desktop : null;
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
            if (!NativeMethods.Windows.TryGetValue(hwnd, out var w)) return false;
            w.Desktop = ((FakeDesktop)desktop).Id;
            return true;
        }
        public bool SwitchToDesktop(IVirtualDesktop desktop)
        { Current = ((FakeDesktop)desktop).Id; return true; }
        public bool RemoveDesktop(IVirtualDesktop desktop)
            => RemoveDesktop(((FakeDesktop)desktop).Id, Current, out _);
        public bool RemoveDesktop(Guid id, Guid preferred, out Guid? currentBefore, Func<bool>? canRemove = null)
        {
            currentBefore = Current;
            DuringLookup?.Invoke();
            if (canRemove != null && !canRemove()) return false;
            RemoveCalls++;
            DuringRemove?.Invoke();
            if (!RemoveSucceeds) return false;
            if (!Desktops.Contains(id)) return true;
            var fallback = DesktopCleanupPolicy.SelectFallback(Desktops.ToArray(), id, preferred, Current);
            if (fallback == null) return false;
            Desktops.Remove(id);
            if (Current == id) Current = fallback.Value;
            foreach (var window in NativeMethods.Windows.Values)
                if (window.Desktop == id) window.Desktop = fallback.Value;
            return true;
        }
        public bool IsWindowPinned(IntPtr hwnd) => false;
        public bool PinWindow(IntPtr hwnd) => true;
        public bool UnpinWindow(IntPtr hwnd) => true;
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
            public bool Visible = true, Minimized, Moving;
            public bool CloakKnown = true;
            public uint Cloak;
            public Guid Desktop;
            public WINDOWPLACEMENT Placement = new() { showCmd = SW_MAXIMIZE };
        }
        public static readonly Dictionary<IntPtr, Window> Windows = new();
        public static int PlacementWrites, ShowCalls, ForegroundWrites;
        public static bool MouseDown;
        public const int VK_LBUTTON = 1, SW_MAXIMIZE = 3;
        public const uint SW_SHOWNORMAL = 1;
        public struct WINDOWPLACEMENT
        {
            public uint length, flags, showCmd;
            public static WINDOWPLACEMENT Default => new();
        }
        public static void Reset()
        { Windows.Clear(); PlacementWrites = ShowCalls = ForegroundWrites = 0; MouseDown = false; }
        public static bool IsWindow(IntPtr hwnd) => Windows.ContainsKey(hwnd);
        public static WindowIdentity ReadWindowIdentity(IntPtr hwnd)
            => Windows.TryGetValue(hwnd, out var w)
                ? new(hwnd, w.ProcessId, w.ThreadId) : default;
        public static bool MatchesWindow(WindowIdentity window)
            => window.IsValid && ReadWindowIdentity(window.Hwnd) == window;
        public static bool IsMoveSizeActive(WindowIdentity window)
            => Windows.TryGetValue(window.Hwnd, out var w) && w.Moving;
        public static short GetAsyncKeyState(int key) => MouseDown ? unchecked((short)0x8000) : (short)0;
        public static IntPtr GetForegroundWindow() => Windows.Keys.FirstOrDefault();
        public static bool GetWindowPlacement(IntPtr hwnd, ref WINDOWPLACEMENT placement)
        {
            if (!Windows.TryGetValue(hwnd, out var w)) return false;
            placement = w.Placement; return true;
        }
        public static bool SetWindowPlacement(IntPtr hwnd, ref WINDOWPLACEMENT placement)
        {
            PlacementWrites++;
            if (!Windows.TryGetValue(hwnd, out var w)) return false;
            w.Placement = placement; return true;
        }
        public static bool ShowWindow(IntPtr hwnd, int command) { ShowCalls++; return true; }
        public static bool SetForegroundWindow(IntPtr hwnd) { ForegroundWrites++; return true; }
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
        public static bool IsWindowElevated(IntPtr hwnd) => false;
        public static uint GetWindowThreadProcessId(IntPtr hwnd, out int pid)
        { var id = ReadWindowIdentity(hwnd); pid = id.ProcessId; return id.ThreadId; }
    }
}
