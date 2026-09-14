using System.Runtime.InteropServices;
using System.Text;

namespace MaximizeToVirtualDesktop.Interop;

internal static partial class NativeMethods
{
    internal const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
    internal const uint EVENT_OBJECT_CLOAKED = 0x8017;
    internal const uint EVENT_OBJECT_UNCLOAKED = 0x8018;

    [DllImport("user32.dll")]
    private static extern IntPtr GetShellWindow();

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int GetClassName(IntPtr hwnd, StringBuilder buffer, int count);

    // GWL_STYLE/GWL_EXSTYLE are 32-bit style values on both x64 and ARM64.
    [DllImport("user32.dll", EntryPoint = "GetWindowLongW", SetLastError = true)]
    private static extern int GetWindowStyleValue(IntPtr hwnd, int index);

    private static bool TryReadAutomaticStyle(IntPtr hwnd, int index, out uint style)
    {
        Marshal.SetLastPInvokeError(0);
        int value = GetWindowStyleValue(hwnd, index);
        style = unchecked((uint)value);
        return value != 0 || Marshal.GetLastPInvokeError() == 0;
    }

    internal static AutomaticMaximizeSnapshot ReadAutomaticMaximizeSnapshot(WindowIdentity window)
    {
        bool maximized = false;
        AutomaticMaximizeSnapshot Reject(string reason) => new(window, maximized, false, reason);
        if (!MatchesWindow(window)) return Reject("invalid-identity");
        var placement = WINDOWPLACEMENT.Default;
        if (!GetWindowPlacement(window.Hwnd, ref placement)) return Reject("placement-unavailable");
        maximized = placement.showCmd == SW_MAXIMIZE;
        if (window.ProcessId == Environment.ProcessId) return Reject("own-process");
        if (!IsTopLevelWindow(window.Hwnd)) return Reject("not-root-window");
        if (!IsWindowVisible(window.Hwnd)) return Reject("hidden");
        if (IsIconic(window.Hwnd)) return Reject("minimized");
        if (!TryGetCloakFlags(window.Hwnd, out uint cloak)) return Reject("cloak-unavailable");
        if (cloak != 0) return Reject($"cloaked:0x{cloak:X}");
        // Exact root equality, not just PID equality: hosts can own unrelated windows.
        IntPtr foreground = GetForegroundWindow();
        if (foreground == IntPtr.Zero || GetAncestor(foreground, GA_ROOT) != window.Hwnd)
            return Reject("not-foreground");
        if (window.Hwnd == GetShellWindow()) return Reject("shell-window");
        var className = new StringBuilder(256);
        if (GetClassName(window.Hwnd, className, className.Capacity) == 0)
            return Reject("class-unavailable");
        if (className.ToString() is "Progman" or "WorkerW" or "Shell_TrayWnd" or "Shell_SecondaryTrayWnd")
            return Reject("shell-surface");
        if (!TryReadAutomaticStyle(window.Hwnd, -16, out uint style)
            || !TryReadAutomaticStyle(window.Hwnd, -20, out uint extendedStyle))
            return Reject("style-unavailable");
        if ((style & 0x40000000u) != 0) return Reject("child-style"); // WS_CHILD
        if ((extendedStyle & (0x00000080u | 0x08000000u)) != 0)
            return Reject("tool-or-noactivate"); // WS_EX_TOOLWINDOW / WS_EX_NOACTIVATE
        if (!MatchesWindow(window)) return Reject("identity-changed");
        return new(window, maximized, true, "eligible");
    }
}
