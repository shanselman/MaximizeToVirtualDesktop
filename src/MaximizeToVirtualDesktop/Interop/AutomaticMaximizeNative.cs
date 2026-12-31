using System.Runtime.InteropServices;

namespace MaximizeToVirtualDesktop.Interop;

internal static partial class NativeMethods
{
    internal const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
    internal const uint EVENT_OBJECT_CLOAKED = 0x8017;
    internal const uint EVENT_OBJECT_UNCLOAKED = 0x8018;

    [DllImport("user32.dll")]
    private static extern IntPtr GetShellWindow();

    [DllImport("user32.dll", EntryPoint = "GetClassNameW", ExactSpelling = true)]
    private static extern unsafe int GetClassName(IntPtr hwnd, char* buffer, int count);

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

    internal static AutomaticMaximizeSnapshot ReadAutomaticMaximizeSnapshot(WindowIdentity window,
        bool validatedRoot = false)
    {
        bool maximized = false;
        AutomaticMaximizeSnapshot Reject(string reason) => new(window, maximized, false, reason);
        // WinEvent callbacks already read the identity and validated the root.
        // Delayed checks must start from scratch. Always recheck before admission.
        if (!validatedRoot && !MatchesWindow(window)) return Reject("invalid-identity");
        var placement = WINDOWPLACEMENT.Default;
        if (!GetWindowPlacement(window.Hwnd, ref placement)) return Reject("placement-unavailable");
        maximized = placement.showCmd == SW_MAXIMIZE;
        if (window.ProcessId == Environment.ProcessId) return Reject("own-process");
        if (!validatedRoot && !IsTopLevelWindow(window.Hwnd)) return Reject("not-root-window");
        if (!IsWindowVisible(window.Hwnd)) return Reject("hidden");
        if (IsIconic(window.Hwnd)) return Reject("minimized");
        if (!TryGetCloakFlags(window.Hwnd, out uint cloak)) return Reject("cloak-unavailable");
        if (cloak != 0) return Reject($"cloaked:0x{cloak:X}");
        // Exact root equality, not just PID equality: hosts can own unrelated windows.
        if (!IsForegroundRoot(window.Hwnd)) return Reject("not-foreground");
        if (ApplicationWindowRejection(window.Hwnd, out _, out _) is { } reason) return Reject(reason);
        if (!MatchesWindow(window)) return Reject("identity-changed");
        return new(window, maximized, true, "eligible");
    }

    private static unsafe string? ApplicationWindowRejection(nint hwnd, out uint style, out bool taskbar)
    {
        style = 0;
        taskbar = false;
        if (hwnd == GetShellWindow()) return "shell-window";
        const int capacity = 256;
        char* buffer = stackalloc char[capacity];
        int length = GetClassName(hwnd, buffer, capacity);
        if (length == 0) return "class-unavailable";
        var className = new ReadOnlySpan<char>(buffer, length);
        taskbar = className is "Shell_TrayWnd" or "Shell_SecondaryTrayWnd";
        if (taskbar || className is "Progman" or "WorkerW")
            return "shell-surface";
        if (!TryReadAutomaticStyle(hwnd, -16, out style)
            || !TryReadAutomaticStyle(hwnd, -20, out uint extendedStyle))
            return "style-unavailable";
        if ((style & 0x40000000u) != 0) return "child-style"; // WS_CHILD
        if ((extendedStyle & (0x00000080u | 0x08000000u)) != 0)
            return "tool-or-noactivate"; // WS_EX_TOOLWINDOW / WS_EX_NOACTIVATE
        return null;
    }
}
