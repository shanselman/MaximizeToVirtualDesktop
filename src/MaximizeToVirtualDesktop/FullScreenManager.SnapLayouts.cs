using System.Diagnostics;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed partial class FullScreenManager
{
    // Restoring a layout can generate LOCATIONCHANGE for the same windows
    // during the return slide. Don't immediately send them back.
    private long _suppressAutoLayoutUntil;
    internal bool CanObserveSnapLayout => !IsBusy && _tickCount() >= _suppressAutoLayoutUntil;

    internal void MoveSnapLayout(WindowIdentity anchor)
    {
        if (_settings.SnapLayoutMode == SnapLayoutMode.Automatic && CanObserveSnapLayout)
            RunOperation(() => TryMoveSnapLayout(anchor, automatic: true));
    }

    // Only a missing or out-of-scope layout falls through to the ordinary
    // hotkey. A failed group move must never maximize one member instead.
    private bool TryMoveSnapLayout(WindowIdentity anchor, bool automatic)
    {
        if (!NativeMethods.MatchesWindow(anchor) || _tracker.IsTracked(anchor.Hwnd)) return true;
        var layout = NativeMethods.FindSnapLayout(anchor.Hwnd, _settings.SnapMaxWindows);
        if (layout.Length < 2 || (!_settings.IncludeManualLayouts
            && layout.Any(frame => !NativeMethods.IsWindowArranged(frame.Hwnd)))) return false;

        if (!MoveLayoutCore(anchor, layout) && !automatic && _settings.ShowSwitchPopup)
            NotificationOverlay.ShowNotification("Could not move layout",
                "Check that all windows can move and are unpinned.", anchor.Hwnd);
        return true;
    }

    private bool MoveLayoutCore(WindowIdentity anchor, SnapWindow[] layout)
    {
        // Capture all identities before the first Shell query can pump messages.
        var windows = layout.Select(frame => NativeMethods.ReadWindowIdentity(frame.Hwnd)).ToArray();
        if (!windows.Contains(anchor) || windows.Any(w => !w.IsValid || _tracker.IsTracked(w.Hwnd))
            || _vds.GetCurrentDesktopId() is not { } original
            || _tracker.GetAll().Any(entry => entry.TempDesktopId == original)) return false;

        foreach (var window in windows)
        {
            if (_vds.GetDesktopIdForWindow(window.Hwnd) != original
                || ReadPinState(window.Hwnd, includeApp: true) != false
                || !NativeMethods.MatchesWindow(window) || InputActive(window)) return false;
        }

        if (_vds.GetCurrentDesktopId() != original
            || !layout.SequenceEqual(NativeMethods.FindSnapLayout(anchor.Hwnd, _settings.SnapMaxWindows)))
            return false;

        var (desktop, desktopId) = _vds.CreateDesktop();
        if (desktop == null || desktopId == null) return false;

        string label = $"Layout ({layout.Length} windows)";
        var entries = windows.Select(w => new TrackingEntry(w, original, desktopId.Value,
            desktop, label, default, IsSnapLayout: true)).ToArray();
        _tracker.TrackDesktop(entries);
        bool switched = false;
        try
        {
            _vds.SetDesktopName(desktop, $"[MVD] {label}");
            // Move the foreground window last to keep focus on the source
            // until all other members have moved.
            foreach (var entry in entries.OrderBy(e => e.Identity == anchor))
            {
                var current = _vds.GetDesktopIdForWindow(entry.Hwnd);
                if (_vds.GetCurrentDesktopId() != original
                    || !ReferenceEquals(_tracker.Get(entry.Hwnd), entry)
                    || !NativeMethods.MatchesWindow(entry.Identity)
                    || InputActive(entry.Identity)) return false;
                // The Shell can carry related views along on an earlier move.
                if (current == desktopId) continue;
                if (current != original || !NativeMethods.IsForegroundRoot(anchor.Hwnd)
                    || !_vds.MoveWindowToDesktop(entry.Hwnd, desktop)) return false;
            }

            if (windows.Any(w => _vds.GetDesktopIdForWindow(w.Hwnd) != desktopId)
                || _vds.GetCurrentDesktopId() != original
                || windows.Any(w => !NativeMethods.MatchesWindow(w) || InputActive(w))
                || !_vds.SwitchToDesktop(desktop, _settings.AnimateDesktopSwitches)) return false;
            switched = true;
        }
        finally
        {
            // Removing the shared desktop migrates even a partially moved set
            // to the original desktop. Keep ownership if removal needs a retry.
            if (!switched && ReferenceEquals(_tracker.Get(entries[0].Hwnd), entries[0]))
            {
                Trace.WriteLine($"FullScreenManager: Rolling back layout desktop {desktopId}.");
                RequestCleanup(entries[0].Hwnd, CleanupReason.Rollback);
            }
        }

        if (NativeMethods.MatchesWindow(anchor))
        {
            if (!NativeMethods.IsForegroundRoot(anchor.Hwnd)) NativeMethods.SetForegroundWindow(anchor.Hwnd);
            if (_settings.ShowSwitchPopup)
                NotificationOverlay.ShowNotification("→ Virtual Desktop", label, anchor.Hwnd);
        }
        return true;
    }

    private static bool InputActive(WindowIdentity window)
        => (NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0
            || NativeMethods.IsMoveSizeActive(window);
}
