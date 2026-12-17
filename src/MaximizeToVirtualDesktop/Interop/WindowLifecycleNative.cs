using System.Runtime.InteropServices;

namespace MaximizeToVirtualDesktop.Interop;

internal static partial class NativeMethods
{
    internal const int VK_LBUTTON = 0x01;
    internal const uint EVENT_SYSTEM_MOVESIZESTART = 0x000A;
    private const uint GA_ROOT = 2;
    private const uint GUI_INMOVESIZE = 0x0002;

    [DllImport("user32.dll")]
    private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetGUIThreadInfo(uint threadId, ref GUITHREADINFO info);

    [StructLayout(LayoutKind.Sequential)]
    private struct GUITHREADINFO
    {
        public uint cbSize, flags;
        public IntPtr hwndActive, hwndFocus, hwndCapture, hwndMenuOwner, hwndMoveSize, hwndCaret;
        public RECT rcCaret;
    }

    internal static WindowIdentity ReadWindowIdentity(IntPtr hwnd)
    {
        uint threadId = GetWindowThreadProcessId(hwnd, out int processId);
        return new(hwnd, processId, threadId);
    }

    internal static bool MatchesWindow(WindowIdentity window)
        => window.IsValid && IsWindow(window.Hwnd) && ReadWindowIdentity(window.Hwnd) == window;

    internal static IntPtr RootWindow(IntPtr hwnd) => GetAncestor(hwnd, GA_ROOT);

    internal static bool IsTopLevelWindow(IntPtr hwnd)
        => hwnd != IntPtr.Zero && RootWindow(hwnd) == hwnd;

    /// <summary>Same foreground test automatic admission uses, without the rest of the snapshot.</summary>
    internal static bool IsForegroundRoot(IntPtr hwnd)
    {
        IntPtr foreground = GetForegroundWindow();
        return foreground != IntPtr.Zero && RootWindow(foreground) == hwnd;
    }

    internal static unsafe bool IsClassicConsole(IntPtr hwnd)
    {
        char* name = stackalloc char[32];
        int length = GetClassName(hwnd, name, 32);
        return new ReadOnlySpan<char>(name, length) is "ConsoleWindowClass";
    }

    internal static bool IsMoveSizeActive(WindowIdentity window)
    {
        if (!MatchesWindow(window)) return false;
        var info = new GUITHREADINFO { cbSize = (uint)Marshal.SizeOf<GUITHREADINFO>() };
        if (!GetGUIThreadInfo(window.ThreadId, ref info))
        {
            // Classic consoles can report the non-GUI client thread instead of conhost.
            // Only for that case, query the real foreground input queue if active.
            const int ErrorInvalidParameter = 87;
            if (Marshal.GetLastPInvokeError() != ErrorInvalidParameter || !IsClassicConsole(window.Hwnd)) return true;
            if (!IsForegroundRoot(window.Hwnd)) return false;
            if (!GetGUIThreadInfo(0, ref info)) return true;
        }
        return (info.flags & GUI_INMOVESIZE) != 0 || info.hwndMoveSize != IntPtr.Zero;
    }

    internal const uint EVENT_OBJECT_SHOW = 0x8002;
    internal const uint EVENT_OBJECT_HIDE = 0x8003;
    private const uint DWMWA_CLOAKED = 14;
    private const uint DWMWA_TRANSITIONS_FORCEDISABLED = 3;

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsIconic(IntPtr hwnd);

    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(IntPtr hwnd, uint attribute,
        out uint value, uint size);

    internal static bool TryGetCloakFlags(IntPtr hwnd, out uint flags)
        => DwmGetWindowAttribute(hwnd, DWMWA_CLOAKED, out flags, sizeof(uint)) >= 0;

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, uint attribute,
        ref int value, uint size);

    // Reading this attribute isn't guaranteed. Never override a policy we can't restore.
    internal static bool? GetTransitionsDisabled(IntPtr hwnd)
        => DwmGetWindowAttribute(hwnd, DWMWA_TRANSITIONS_FORCEDISABLED, out uint value, sizeof(uint)) >= 0
            ? value != 0 : null;

    internal static bool SetTransitionsDisabled(IntPtr hwnd, bool disabled)
    {
        int value = disabled ? 1 : 0;
        return DwmSetWindowAttribute(hwnd, DWMWA_TRANSITIONS_FORCEDISABLED, ref value, sizeof(int)) >= 0;
    }
}
