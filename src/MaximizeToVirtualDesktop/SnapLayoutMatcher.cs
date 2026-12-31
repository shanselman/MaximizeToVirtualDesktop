using System.Drawing;

namespace MaximizeToVirtualDesktop;

internal readonly record struct SnapWindow(nint Hwnd, Rectangle Bounds);

internal static class SnapLayoutMatcher
{
    private const int Limit = 6;

    // Inspect the visible layout in Z order. Never pick a matching window from
    // behind an unrelated one. A zero handle represents an ineligible occluder.
    internal static SnapWindow[] Find(Rectangle workArea, IReadOnlyList<SnapWindow> windows,
        nint anchor, int maxWindows, int tolerance)
    {
        if (anchor == 0 || maxWindows < 2 || tolerance < 0
            || workArea.Width <= tolerance || workArea.Height <= tolerance)
            return [];

        var outer = Rectangle.Inflate(workArea, tolerance, tolerance);
        Span<SnapWindow> selected = stackalloc SnapWindow[Limit];
        Span<Rectangle> byTop = stackalloc Rectangle[Limit];
        int count = 0;
        bool hasAnchor = false;
        foreach (var window in windows)
        {
            var visible = Rectangle.Intersect(window.Bounds, workArea);
            if (visible.Width <= tolerance || visible.Height <= tolerance
                || Covers(visible, byTop[..count], tolerance))
                continue;

            if (window.Hwnd == 0 || !outer.Contains(window.Bounds)) return [];
            foreach (var prior in selected[..count])
            {
                var overlap = Rectangle.Intersect(prior.Bounds, visible);
                if (window.Hwnd == prior.Hwnd
                    || (overlap.Width > tolerance && overlap.Height > tolerance))
                    return [];
            }

            hasAnchor |= window.Hwnd == anchor;
            selected[count] = window;
            byTop[count++] = visible;
            byTop[..count].Sort(static (a, b) => a.Top.CompareTo(b.Top));
            if (Covers(workArea, byTop[..count], tolerance))
                return count >= 2 && hasAnchor ? selected[..count].ToArray() : [];
            if (count == Limit || count == maxWindows) return [];
        }
        return [];
    }

    // A gap wider and taller than the tolerated seams can always be extended
    // left to the target edge or a frame's right edge. At each such x, sweep
    // down the frames intersecting the next tolerance + 1 pixels.
    private static bool Covers(Rectangle target, ReadOnlySpan<Rectangle> byTop, int tolerance)
    {
        for (int i = -1; i < byTop.Length; i++)
        {
            int x = i < 0 ? target.Left : byTop[i].Right;
            if (x < target.Left || x + tolerance >= target.Right) continue;
            int y = target.Top;
            foreach (var frame in byTop)
            {
                if (frame.Top > y + tolerance) break;
                if (frame.Right > x && frame.Left <= x + tolerance)
                    y = Math.Max(y, frame.Bottom);
            }
            if (y + tolerance < target.Bottom) return false;
        }
        return true;
    }
}
