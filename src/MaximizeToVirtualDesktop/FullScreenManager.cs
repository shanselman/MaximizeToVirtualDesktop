using System.Diagnostics;
using System.Runtime.InteropServices;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

/// <summary>
/// Orchestrates the "maximize to virtual desktop" and "restore from virtual desktop" flows.
/// Every mutating step has rollback if the next step fails.
/// </summary>
internal sealed class FullScreenManager
{
    private readonly VirtualDesktopService _vds;
    private readonly FullScreenTracker _tracker;
    private readonly AppSettings _settings;
    private readonly Func<long> _tickCount;
    private bool _operationInProgress;
    internal bool IsBusy => _operationInProgress;
    internal NormalMaximizeIntent NormalClicks { get; } = new();
    private enum CleanupReason { Restore, ObservedRestore, Hidden, Destroyed }
    private sealed record CleanupRequest(TrackingEntry Entry, CleanupReason Reason)
    {
        public long RetryAt { get; set; }
    }
    private readonly Dictionary<IntPtr, CleanupRequest> _pendingCleanup = new();
    internal bool HasPendingCleanup => _pendingCleanup.Count != 0;

    public FullScreenManager(VirtualDesktopService vds, FullScreenTracker tracker, AppSettings settings,
        Func<long>? tickCount = null)
    {
        _vds = vds;
        _tracker = tracker;
        _settings = settings;
        _tickCount = tickCount ?? (() => Environment.TickCount64);
    }

    /// <summary>
    /// Toggle: if window is tracked, restore it. Otherwise, maximize it to a new desktop.
    /// </summary>
    public void Toggle(IntPtr hwnd)
    {
        RunOperation(() =>
        {
            if (!NativeMethods.IsWindow(hwnd)) return;
            if (NativeMethods.IsMoveSizeActive(NativeMethods.ReadWindowIdentity(hwnd))) return;
            NormalClicks.Forget(hwnd);
            if (_tracker.IsTracked(hwnd)) RestoreCore(hwnd);
            else MaximizeToDesktopCore(hwnd);
        });
    }

    private void RunOperation(Action action)
    {
        // COM can pump messages on the STA. Do not mutate desktop state reentrantly.
        // WindowMonitor keeps observations pending while this guard is held.
        if (_operationInProgress)
        {
            Trace.WriteLine("FullScreenManager: Ignoring reentrant desktop operation.");
            return;
        }
        _operationInProgress = true;
        try { action(); }
        finally { _operationInProgress = false; }
    }

    /// <summary>
    /// Send a window to a new virtual desktop, maximized.
    /// Only the clicked window is moved; other windows from the same process are not affected.
    /// </summary>
    public void MaximizeToDesktop(IntPtr hwnd) => RunOperation(() => MaximizeToDesktopCore(hwnd));

    private void MaximizeToDesktopCore(IntPtr hwnd)
    {
        // 1. Capture identity before the first Shell call. COM can pump messages.
        var identity = NativeMethods.ReadWindowIdentity(hwnd);
        if (!identity.IsValid || !NativeMethods.IsWindow(hwnd))
        {
            Trace.WriteLine($"FullScreenManager: hwnd {hwnd} is not valid, aborting maximize.");
            return;
        }

        if (_tracker.IsTracked(hwnd))
        {
            Trace.WriteLine($"FullScreenManager: hwnd {hwnd} already tracked, ignoring duplicate maximize.");
            return;
        }

        // 2. Record the original desktop and placement.
        var originalDesktopId = _vds.GetDesktopIdForWindow(hwnd);
        if (originalDesktopId == null)
        {
            Trace.WriteLine("FullScreenManager: Could not determine original desktop, aborting.");
            return;
        }

        var originalPlacement = NativeMethods.WINDOWPLACEMENT.Default;
        if (!NativeMethods.GetWindowPlacement(hwnd, ref originalPlacement))
        {
            Trace.WriteLine("FullScreenManager: Could not get window placement, aborting.");
            return;
        }

        // 3. Create new virtual desktop
        var (tempDesktop, tempDesktopId) = _vds.CreateDesktop();
        if (tempDesktop == null || tempDesktopId == null)
        {
            Trace.WriteLine("FullScreenManager: Failed to create desktop, aborting.");
            return;
        }

        // 4. Name the desktop after the window title (or process name as fallback)
        string? processName = null;
        try
        {
            NativeMethods.GetWindowThreadProcessId(hwnd, out int processId);
            using var process = Process.GetProcessById(processId);
            processName = !string.IsNullOrWhiteSpace(process.MainWindowTitle)
                ? process.MainWindowTitle
                : process.ProcessName;
            _vds.SetDesktopName(tempDesktop, $"[MVD] {processName}");
        }
        catch
        {
            // Non-critical, continue
        }

        // 5. Move only the requested window.
        if (!NativeMethods.MatchesWindow(identity) || !_vds.MoveWindowToDesktop(hwnd, tempDesktop))
        {
            Trace.WriteLine($"FullScreenManager: Failed to move window {hwnd}, rolling back.");
            _vds.RemoveDesktop(tempDesktop);
            Marshal.ReleaseComObject(tempDesktop);
            return;
        }

        // 6. Switch to the new desktop
        if (!_vds.SwitchToDesktop(tempDesktop))
        {
            Trace.WriteLine("FullScreenManager: Failed to switch desktop, rolling back.");
            var origDesktop = _vds.FindDesktop(originalDesktopId.Value);
            try
            {
                if (origDesktop != null && NativeMethods.MatchesWindow(identity))
                    _vds.MoveWindowToDesktop(hwnd, origDesktop);
            }
            finally
            {
                if (origDesktop != null) Marshal.ReleaseComObject(origDesktop);
            }
            _vds.RemoveDesktop(tempDesktop);
            Marshal.ReleaseComObject(tempDesktop);
            return;
        }

        // 7. Save ownership before yielding to the UI loop, even if the window
        // disappeared during the switch. Cleanup still owns the new desktop.
        var entry = new TrackingEntry(identity, originalDesktopId.Value, tempDesktopId.Value,
            tempDesktop, processName, originalPlacement);
        _tracker.Track(entry);
        if (!NativeMethods.MatchesWindow(identity)) return;

        // 8. Maximize the primary window — delay lets desktop switch animation finish first
        bool elevated = NativeMethods.IsWindowElevated(hwnd);
        if (elevated)
        {
            Trace.WriteLine("FullScreenManager: Window is elevated, cannot maximize via UIPI.");
            if (_settings.ShowSwitchPopup)
            {
                NotificationOverlay.ShowNotification("⚠ Elevated Window",
                    "Press Win+↑ to maximize", hwnd);
            }
        }
        else
        {
            Thread.Sleep(250);
            NativeMethods.ShowWindow(hwnd, NativeMethods.SW_MAXIMIZE);
        }
        NativeMethods.SetForegroundWindow(hwnd);

        if (_settings.ShowSwitchPopup)
        {
            NotificationOverlay.ShowNotification("→ Virtual Desktop", processName ?? "", hwnd);
        }
        Trace.WriteLine($"FullScreenManager: Successfully moved window to desktop {tempDesktopId}");
    }

    /// <summary>
    /// Restore a tracked window: move it back to its original desktop, restore window state,
    /// switch back, and remove the temp desktop.
    /// </summary>
    public void Restore(IntPtr hwnd) => RunOperation(() => RestoreCore(hwnd));

    private void RestoreCore(IntPtr hwnd) => RequestCleanup(hwnd, CleanupReason.Restore);

    // An observation can be superseded by a new maximize. An explicit request
    // from Toggle or Restore All must survive that change.
    internal void RestoreObserved(TrackingEntry entry)
    {
        if (ReferenceEquals(_tracker.Get(entry.Hwnd), entry))
            RunOperation(() => RequestCleanup(entry.Hwnd, CleanupReason.ObservedRestore));
    }

    public void HandleWindowDestroyed(IntPtr hwnd)
        => RunOperation(() => RequestCleanup(hwnd, CleanupReason.Destroyed));

    public void HandleWindowHidden(IntPtr hwnd)
        => RunOperation(() => RequestCleanup(hwnd, CleanupReason.Hidden));

    internal bool IsHiddenCandidate(TrackingEntry entry, ref Guid? currentDuringScan)
    {
        // Both callers check the identity before deciding stale vs. hidden.
        if (NativeMethods.IsWindowVisible(entry.Hwnd)) return false;
        bool cloakKnown = NativeMethods.TryGetCloakFlags(entry.Hwnd, out uint cloak);
        if (!cloakKnown || cloak != 0) return false;
        bool desktopConfirmed = _vds.GetDesktopIdForWindow(entry.Hwnd) == entry.TempDesktopId;
        if (!desktopConfirmed)
        {
            // Several tray windows can lack a queryable desktop. A previous
            // read in this scan may rule out the fallback, never authorize it.
            if (currentDuringScan != null && currentDuringScan != entry.TempDesktopId) return false;
            currentDuringScan = _vds.GetCurrentDesktopId();
            desktopConfirmed = currentDuringScan == entry.TempDesktopId;
        }
        if (!desktopConfirmed) return false;
        return DesktopCleanupPolicy.IsHiddenCandidate(true,
            NativeMethods.IsWindowVisible(entry.Hwnd),
            cloakKnown, cloak, desktopConfirmed, NativeMethods.IsMoveSizeActive(entry.Identity));
    }

    internal void CancelHiddenCleanup(TrackingEntry entry)
    {
        if (_pendingCleanup.TryGetValue(entry.Hwnd, out var pending)
            && pending.Reason == CleanupReason.Hidden && ReferenceEquals(pending.Entry, entry))
            _pendingCleanup.Remove(entry.Hwnd);
    }

    private void RequestCleanup(IntPtr hwnd, CleanupReason reason)
    {
        var entry = _tracker.Get(hwnd);
        if (entry == null) return;
        var request = _pendingCleanup.GetValueOrDefault(hwnd);
        if (request != null && ReferenceEquals(request.Entry, entry)
            && request.Reason == CleanupReason.Restore && reason == CleanupReason.ObservedRestore) return;
        if (request == null || !ReferenceEquals(request.Entry, entry) || request.Reason != reason)
        {
            request = new CleanupRequest(entry, reason);
            _pendingCleanup[hwnd] = request;
        }
        if (request.RetryAt <= _tickCount()) TryCompleteCleanup(request);
    }

    private static bool InputActive(TrackingEntry entry, bool alive)
    {
        if ((NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0) return true;
        var foreground = NativeMethods.ReadWindowIdentity(NativeMethods.GetForegroundWindow());
        return (foreground.IsValid && NativeMethods.IsMoveSizeActiveOnThread(foreground.ThreadId))
            || (alive && foreground.ThreadId != entry.Identity.ThreadId
                && NativeMethods.IsMoveSizeActiveOnThread(entry.Identity.ThreadId));
    }

    private bool CanRemove(CleanupRequest request, bool afterLookup)
    {
        var entry = request.Entry;
        if (!ReferenceEquals(_tracker.Get(entry.Hwnd), entry)
            || !ReferenceEquals(_pendingCleanup.GetValueOrDefault(entry.Hwnd), request)) return false;
        if (!afterLookup && request.Reason != CleanupReason.ObservedRestore) return true;
        bool alive = NativeMethods.MatchesWindow(entry.Identity);
        if (afterLookup && InputActive(entry, alive)) return false;
        if (!alive) return true;
        if (request.Reason == CleanupReason.Hidden && (NativeMethods.IsWindowVisible(entry.Hwnd)
            || !NativeMethods.TryGetCloakFlags(entry.Hwnd, out uint cloak) || cloak != 0))
        {
            _pendingCleanup.Remove(entry.Hwnd);
            return false;
        }
        if (request.Reason == CleanupReason.ObservedRestore)
        {
            var current = NativeMethods.WINDOWPLACEMENT.Default;
            if (!NativeMethods.GetWindowPlacement(entry.Hwnd, ref current)) return false;
            if (current.showCmd == NativeMethods.SW_MAXIMIZE || !NativeMethods.IsWindowVisible(entry.Hwnd))
            {
                _pendingCleanup.Remove(entry.Hwnd);
                return false;
            }
        }
        return true;
    }

    private void TryCompleteCleanup(CleanupRequest request)
    {
        var entry = request.Entry;
        if (!ReferenceEquals(_tracker.Get(entry.Hwnd), entry))
        {
            _pendingCleanup.Remove(entry.Hwnd);
            return;
        }
        request.RetryAt = _tickCount() + 1000;
        bool alive = NativeMethods.MatchesWindow(entry.Identity);
        if (InputActive(entry, alive)) return;
        if (request.Reason == CleanupReason.Destroyed && alive) return;
        Guid? freshDesktop = null;
        if (request.Reason == CleanupReason.Hidden && alive && !IsHiddenCandidate(entry, ref freshDesktop))
        {
            // A show or cloak change cancels the old hide decision.
            _pendingCleanup.Remove(entry.Hwnd);
            return;
        }

        // A posted cancellation can run while the Shell resolves either desktop.
        if (!CanRemove(request, afterLookup: false)) return;
        if (!_vds.RemoveDesktop(entry.TempDesktopId, entry.OriginalDesktopId, out var currentBefore,
                () => CanRemove(request, afterLookup: true)))
        {
            // Count backoff from the end of a slow Shell failure.
            request.RetryAt = _tickCount() + 1000;
            return;
        }

        // Commit only after removal succeeded (or a successful enumeration found
        // it already absent). Explorer restart may have invalidated this entry.
        _pendingCleanup.Remove(entry.Hwnd);
        if (!_tracker.TryUntrack(entry)) return;
        try { Marshal.ReleaseComObject(entry.TempDesktop); }
        catch (Exception ex) { Trace.WriteLine($"FullScreenManager: Release failed: {ex}"); }

        if (request.Reason is not (CleanupReason.Restore or CleanupReason.ObservedRestore)
            || !NativeMethods.MatchesWindow(entry.Identity)
            || !NativeMethods.IsWindowVisible(entry.Hwnd) || NativeMethods.IsIconic(entry.Hwnd)) return;

        // A drag-to-restore already has the user's new rectangle. Do not overwrite it.
        var placement = NativeMethods.WINDOWPLACEMENT.Default;
        if (request.Reason == CleanupReason.Restore
            && NativeMethods.GetWindowPlacement(entry.Hwnd, ref placement)
            && placement.showCmd == NativeMethods.SW_MAXIMIZE)
        {
            placement = entry.OriginalPlacement;
            placement.showCmd = NativeMethods.SW_SHOWNORMAL;
            if (!NativeMethods.SetWindowPlacement(entry.Hwnd, ref placement))
                Trace.WriteLine("FullScreenManager: Desktop removed but placement restore failed.");
        }
        // Background cleanup must not move focus away from another desktop.
        if (currentBefore == entry.TempDesktopId)
        {
            NativeMethods.SetForegroundWindow(entry.Hwnd);
            if (_settings.ShowSwitchPopup)
                NotificationOverlay.ShowNotification("← Restored", entry.ProcessName ?? "", entry.Hwnd);
        }
    }

    /// <summary>
    /// Clean up all tracked windows — called on app exit.
    /// </summary>
    public void RestoreAll() => RunOperation(() => _tracker.BatchRemovals(RestoreAllCore));

    private void RestoreAllCore()
    {
        var entries = _tracker.GetAll();
        Trace.WriteLine($"FullScreenManager: Restoring {entries.Count} tracked window(s) on exit.");

        foreach (var entry in entries)
        {
            try
            {
                if (ReferenceEquals(_tracker.Get(entry.Hwnd), entry))
                    RestoreCore(entry.Hwnd);
            }
            catch (Exception ex)
            {
                Trace.WriteLine($"FullScreenManager: Error restoring {entry.Hwnd}: {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Remove stale entries for windows that no longer exist.
    /// </summary>
    public void CleanupStaleEntries()
    {
        if (_tracker.Count == 0 && !HasPendingCleanup) return;
        RunOperation(() => _tracker.BatchRemovals(CleanupStaleEntriesCore));
    }

    private void CleanupStaleEntriesCore()
    {
        long scanStart = _tickCount();
        foreach (var entry in _tracker.GetAll())
            if (ReferenceEquals(_tracker.Get(entry.Hwnd), entry)
                && !NativeMethods.MatchesWindow(entry.Identity))
                RequestCleanup(entry.Hwnd, CleanupReason.Destroyed);
        RetryPendingCleanupCore(scanStart);
    }

    // The monitor already checked for stale identities in its visibility scan.
    internal void RetryPendingCleanup(long scanStart)
    {
        if (HasPendingCleanup) RunOperation(() => RetryPendingCleanupCore(scanStart));
    }

    private void RetryPendingCleanupCore(long scanStart)
    {
        foreach (var request in _pendingCleanup.Values.ToArray())
            if (request.RetryAt <= scanStart) TryCompleteCleanup(request);
    }

    /// <summary>
    /// Toggle pin/unpin of a window to all virtual desktops.
    /// </summary>
    public void PinToggle(IntPtr hwnd) => RunOperation(() => PinToggleCore(hwnd));

    private void PinToggleCore(IntPtr hwnd)
    {
        if (!NativeMethods.IsWindow(hwnd))
        {
            Trace.WriteLine($"FullScreenManager: hwnd {hwnd} is not valid, ignoring pin toggle.");
            return;
        }

        string? processName = null;
        try
        {
            NativeMethods.GetWindowThreadProcessId(hwnd, out int pid);
            using var process = System.Diagnostics.Process.GetProcessById(pid);
            processName = !string.IsNullOrWhiteSpace(process.MainWindowTitle)
                ? process.MainWindowTitle
                : process.ProcessName;
        }
        catch { }

        if (_vds.IsWindowPinned(hwnd))
        {
            if (_vds.UnpinWindow(hwnd))
                NotificationOverlay.ShowNotification("📌 Unpinned", processName ?? "", hwnd);
            else
                NotificationOverlay.ShowNotification("⚠ Unpin Failed", processName ?? "", hwnd);
        }
        else
        {
            if (_vds.PinWindow(hwnd))
                NotificationOverlay.ShowNotification("📌 Pinned to All Desktops", processName ?? "", hwnd);
            else
                NotificationOverlay.ShowNotification("⚠ Pin Failed", processName ?? "", hwnd);
        }
    }

}
