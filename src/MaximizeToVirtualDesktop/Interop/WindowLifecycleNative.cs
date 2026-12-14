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

    [DllImport("user32.dll")]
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

    internal static bool IsTopLevelWindow(IntPtr hwnd)
        => hwnd != IntPtr.Zero && GetAncestor(hwnd, GA_ROOT) == hwnd;

    /// <summary>Same foreground test automatic admission uses, without the rest of the snapshot.</summary>
    internal static bool IsForegroundRoot(IntPtr hwnd)
    {
        IntPtr foreground = GetForegroundWindow();
        return foreground != IntPtr.Zero && GetAncestor(foreground, GA_ROOT) == hwnd;
    }

    internal static bool IsMoveSizeActive(WindowIdentity window)
        => MatchesWindow(window) && IsMoveSizeActiveOnThread(window.ThreadId);

    // Callers with a freshly read identity can query the input thread directly.
    internal static bool IsMoveSizeActiveOnThread(uint threadId)
    {
        var info = new GUITHREADINFO { cbSize = (uint)Marshal.SizeOf<GUITHREADINFO>() };
        // Unknown input-loop state is not permission to switch/remove a desktop.
        return !GetGUIThreadInfo(threadId, ref info)
            || (info.flags & GUI_INMOVESIZE) != 0 || info.hwndMoveSize != IntPtr.Zero;
    }

    internal const uint EVENT_OBJECT_SHOW = 0x8002;
    internal const uint EVENT_OBJECT_HIDE = 0x8003;
    private const uint DWMWA_CLOAKED = 14;

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsIconic(IntPtr hwnd);

    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(IntPtr hwnd, uint attribute,
        out uint value, uint size);

    internal static bool TryGetCloakFlags(IntPtr hwnd, out uint flags)
        => DwmGetWindowAttribute(hwnd, DWMWA_CLOAKED, out flags, sizeof(uint)) >= 0;

}
