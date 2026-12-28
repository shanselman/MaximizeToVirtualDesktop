using System.Runtime.InteropServices;

namespace MaximizeToVirtualDesktop.Interop;

internal static partial class NativeMethods
{
    private const uint DWMWA_EXTENDED_FRAME_BOUNDS = 9;
    private const uint WS_THICKFRAME = 0x00040000;

    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(nint hwnd, uint attribute, out RECT rect, uint size);

    [DllImport("user32.dll")]
    private static extern uint GetDpiForWindow(nint hwnd);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsWindowArranged(nint hwnd);

    // GetWindowRect includes invisible resize borders. DWM and the per-monitor
    // aware tray host's working area both use physical screen coordinates.
    internal static bool TryGetSnapBounds(nint hwnd, out Rectangle bounds)
    {
        bounds = default;
        if (DwmGetWindowAttribute(hwnd, DWMWA_EXTENDED_FRAME_BOUNDS, out RECT rect,
                (uint)Marshal.SizeOf<RECT>()) < 0
            || rect.Left >= rect.Right || rect.Top >= rect.Bottom) return false;
        bounds = Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
        return true;
    }

    internal static SnapWindow[] FindSnapLayout(nint anchor, int maxWindows)
    {
        if (!IsForegroundRoot(anchor)) return [];
        var area = Screen.FromHandle(anchor).WorkingArea;
        int tolerance = (int)((4 * GetDpiForWindow(anchor) + 48) / 96);
        var frames = new List<SnapWindow>();
        bool complete = EnumWindows((hwnd, _) =>
        {
            if (!IsWindowVisible(hwnd) || IsIconic(hwnd)) return true;
            bool cloakKnown = TryGetCloakFlags(hwnd, out uint cloak);
            if ((cloakKnown && cloak != 0) || !TryGetSnapBounds(hwnd, out var bounds)
                || !bounds.IntersectsWith(area)) return true;

            if (ClassifySnapFrame(hwnd, bounds, cloakKnown) is { } frame) frames.Add(frame);
            return true;
        }, 0);
        return complete && IsForegroundRoot(anchor)
            ? SnapLayoutMatcher.Find(area, frames, anchor, maxWindows, tolerance)
            : [];
    }

    internal static SnapWindow? ClassifySnapFrame(nint hwnd, Rectangle bounds, bool cloakKnown)
    {
        // An auto-hide taskbar can overlay the working area. The monitor's
        // working area already accounts for any space reserved by the taskbar.
        var rejection = ApplicationWindowRejection(hwnd, out uint style, out bool taskbar);
        if (taskbar) return null;
        // Keep other occluders in Z order so a dialog or maximized window
        // cannot expose a layout behind it.
        if (!cloakKnown || rejection != null || (style & WS_THICKFRAME) == 0) return new SnapWindow(0, bounds);
        var window = ReadWindowIdentity(hwnd);
        var placement = WINDOWPLACEMENT.Default;
        bool eligible = window.IsValid && window.ProcessId != Environment.ProcessId
            && IsTopLevelWindow(hwnd) && GetWindow(hwnd, GW_OWNER) == 0
            && GetWindowPlacement(hwnd, ref placement) && placement.showCmd == SW_SHOWNORMAL;
        return new SnapWindow(eligible ? hwnd : 0, bounds);
    }
}
