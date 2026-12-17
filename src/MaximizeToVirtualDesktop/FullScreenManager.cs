using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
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
    private enum CleanupReason { Restore, ObservedRestore, Hidden, Destroyed, Rollback }
    private sealed record CleanupRequest(TrackingEntry Entry, CleanupReason Reason)
    {
        public long RetryAt { get; set; }
        public bool SwitchedBack { get; set; }
    }
    private readonly Dictionary<IntPtr, CleanupRequest> _pendingCleanup = new();
    internal bool HasPendingCleanup => _pendingCleanup.Count != 0;
    private readonly Dictionary<IntPtr, (TrackingEntry Entry, System.Windows.Forms.Timer Timer)> _pendingMaximizes = new();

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
    public void Toggle(IntPtr hwnd, bool fromMaximizeButton = false)
    {
        RunOperation(() =>
        {
            if (!NativeMethods.IsWindow(hwnd)) return;
            if (NativeMethods.IsMoveSizeActive(NativeMethods.ReadWindowIdentity(hwnd))) return;
            NormalClicks.Forget(hwnd);
            if (_tracker.IsTracked(hwnd)) RestoreCore(hwnd);
            else MaximizeToDesktopCore(hwnd, fromMaximizeButton);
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

    private void MaximizeToDesktopCore(IntPtr hwnd, bool fromMaximizeButton = false)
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

        var pinned = ReadPinState(hwnd, includeApp: true);
        if (pinned != false)
        {
            NotificationOverlay.ShowNotification("Cannot move window", pinned == true
                ? "Unpin the window or app in Task View first."
                : "Could not verify pin status.", hwnd);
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
        string? processName = GetWindowLabel(hwnd);
        try
        {
            if (processName != null)
                _vds.SetDesktopName(tempDesktop, $"[MVD] {processName}");
        }
        catch
        {
            // Non-critical, continue
        }

        var entry = new TrackingEntry(identity, originalDesktopId.Value, tempDesktopId.Value,
            tempDesktop, processName, originalPlacement);

        // 5. Move only the requested window.
        if (!NativeMethods.MatchesWindow(identity) || !_vds.MoveWindowToDesktop(hwnd, tempDesktop))
        {
            Trace.WriteLine($"FullScreenManager: Failed to move window {hwnd}, rolling back.");
            RollBackDesktop(entry);
            return;
        }

        // 6. When possible, let the Shell reveal an already maximized window.
        bool animateWindow = _settings.AnimateWindowMaximization;
        bool prepared = !animateWindow && TryMaximizeWhileCloaked(entry, fromMaximizeButton);
        if (!_vds.SwitchToDesktop(tempDesktop, _settings.AnimateDesktopSwitches))
        {
            Trace.WriteLine("FullScreenManager: Failed to switch desktop, rolling back.");
            if (prepared) UndoPreparedMaximize(entry);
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
            RollBackDesktop(entry);
            return;
        }

        // 7. Save ownership before yielding to the UI loop, even if the window
        // disappeared during the switch. Cleanup still owns the new desktop.
        _tracker.Track(entry);
        if (!NativeMethods.MatchesWindow(identity)) return;

        // 8. Only schedule a maximize if the window still needs one.
        bool needsActivation = !NativeMethods.IsForegroundRoot(hwnd);
        var placement = NativeMethods.WINDOWPLACEMENT.Default;
        bool placementKnown = NativeMethods.GetWindowPlacement(hwnd, ref placement);
        if (!placementKnown || placement.showCmd != NativeMethods.SW_MAXIMIZE)
        {
            // A restore or drag during the switch can precede Track and its first WinEvent.
            if (prepared || (placementKnown
                && !SameBounds(placement.rcNormalPosition, originalPlacement.rcNormalPosition)))
            {
                _pendingCleanup.TryAdd(hwnd, new CleanupRequest(entry, CleanupReason.ObservedRestore));
                return;
            }
            if (NativeMethods.IsWindowElevated(hwnd))
            {
                Trace.WriteLine("FullScreenManager: Window is elevated, cannot maximize via UIPI.");
                if (_settings.ShowSwitchPopup)
                    NotificationOverlay.ShowNotification("⚠ Elevated Window", "Press Win+↑ to maximize", hwnd);
            }
            else ScheduleMaximize(entry, animateWindow, needsActivation);
        }
        if (!ReferenceEquals(_tracker.Get(hwnd), entry) || !NativeMethods.MatchesWindow(identity)) return;
        if (needsActivation && !NativeMethods.IsForegroundRoot(hwnd)) NativeMethods.SetForegroundWindow(hwnd);

        if (_settings.ShowSwitchPopup)
        {
            NotificationOverlay.ShowNotification("→ Virtual Desktop", processName ?? "", hwnd);
        }
        Trace.WriteLine($"FullScreenManager: Successfully moved window to desktop {tempDesktopId}");
    }

    private bool TryMaximizeWhileCloaked(TrackingEntry entry, bool fromMaximizeButton)
    {
        const uint DwmCloakedShell = 2;
        var hwnd = entry.Hwnd;
        if (entry.OriginalPlacement.showCmd != NativeMethods.SW_SHOWNORMAL
            || !NativeMethods.TryGetCloakFlags(hwnd, out uint cloak) || cloak != DwmCloakedShell
            || _vds.GetCurrentDesktopId() != entry.OriginalDesktopId
            || ReadPinState(hwnd, includeApp: true) != false
            || _vds.GetDesktopIdForWindow(hwnd) != entry.TempDesktopId) return false;

        // Shell calls can pump messages. Only the suppressed button-down belongs to us.
        var placement = NativeMethods.WINDOWPLACEMENT.Default;
        if (!NativeMethods.MatchesWindow(entry.Identity) || NativeMethods.IsWindowElevated(hwnd)
            || !NativeMethods.IsWindowVisible(hwnd) || NativeMethods.IsIconic(hwnd)
            || (!fromMaximizeButton && (NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0)
            || NativeMethods.IsMoveSizeActive(entry.Identity)
            || !NativeMethods.TryGetCloakFlags(hwnd, out cloak) || cloak != DwmCloakedShell
            || !NativeMethods.GetWindowPlacement(hwnd, ref placement)
            || placement.showCmd != NativeMethods.SW_SHOWNORMAL
            || !SameBounds(placement.rcNormalPosition, entry.OriginalPlacement.rcNormalPosition)) return false;

        placement.showCmd = NativeMethods.SW_MAXIMIZE;
        if (!NativeMethods.SetWindowPlacement(hwnd, ref placement)) return false;
        return !NativeMethods.GetWindowPlacement(hwnd, ref placement) || placement.showCmd == NativeMethods.SW_MAXIMIZE;
    }

    private static void UndoPreparedMaximize(TrackingEntry entry)
    {
        var hwnd = entry.Hwnd;
        var current = NativeMethods.WINDOWPLACEMENT.Default;
        var original = entry.OriginalPlacement;
        // The window may still be on the inactive desktop.
        original.showCmd = NativeMethods.SW_SHOWNOACTIVATE;
        if (!NativeMethods.MatchesWindow(entry.Identity) || !NativeMethods.IsWindowVisible(hwnd)
            || NativeMethods.IsIconic(hwnd) || NativeMethods.IsMoveSizeActive(entry.Identity)
            || !NativeMethods.GetWindowPlacement(hwnd, ref current) || current.showCmd != NativeMethods.SW_MAXIMIZE
            || !SameBounds(current.rcNormalPosition, original.rcNormalPosition)) return;

        if (!NativeMethods.SetWindowPlacement(hwnd, ref original))
            Trace.WriteLine("FullScreenManager: Could not restore placement after a failed desktop switch.");
    }

    private static bool SameBounds(NativeMethods.RECT a, NativeMethods.RECT b)
        => a.Left == b.Left && a.Top == b.Top && a.Right == b.Right && a.Bottom == b.Bottom;

    private void RollBackDesktop(TrackingEntry entry)
    {
        // Even a failed move can leave a desktop behind. Keep ownership until
        // removal succeeds, but never apply placement to a window we didn't move.
        _tracker.Track(entry);
        RequestCleanup(entry.Hwnd, CleanupReason.Rollback);
    }

    internal bool IsMaximizePending(TrackingEntry entry)
        => _pendingMaximizes.TryGetValue(entry.Hwnd, out var pending)
            && ReferenceEquals(pending.Entry, entry);

    private void ScheduleMaximize(TrackingEntry entry, bool animateWindow, bool waitingForActivation)
    {
        // Only space out two visible animations. Otherwise try immediately, with
        // a short bounded retry if the Shell hasn't activated the window yet.
        const int slideDelayMs = 250;
        bool defer = animateWindow && _settings.AnimateDesktopSwitches;
        var timer = new System.Windows.Forms.Timer { Interval = defer ? slideDelayMs : 32 };
        long start = _tickCount();
        long expires = start + 1000;
        bool slideExtended = false;
        _pendingMaximizes.Add(entry.Hwnd, (entry, timer));
        void Attempt()
        {
            long now = _tickCount();
            var result = now > expires ? MaximizeResult.Cancel
                : TryCompleteMaximize(entry, expires, waitingForActivation, animateWindow,
                    switchPending: !defer && now - start < slideDelayMs);
            if (result == MaximizeResult.Sliding)
            {
                // Grant one bounded extension, not a fresh deadline on every tick.
                if (!slideExtended) expires += 1000;
                slideExtended = true;
                waitingForActivation = true;
                result = MaximizeResult.Retry;
            }
            if (result == MaximizeResult.Retry && _tickCount() < expires) return;
            CancelMaximize(entry);
            // Focus changes and timer expiry need not produce another location event.
            if (result != MaximizeResult.Done && ReferenceEquals(_tracker.Get(entry.Hwnd), entry))
                _pendingCleanup.TryAdd(entry.Hwnd, new CleanupRequest(entry, CleanupReason.ObservedRestore));
        }
        if (!defer) Attempt();
        if (!IsMaximizePending(entry)) return;
        timer.Tick += (_, _) =>
        {
            if (IsMaximizePending(entry) && !_operationInProgress) RunOperation(Attempt);
        };
        timer.Start();
    }

    private enum MaximizeResult { Done, Cancel, Retry, Sliding }

    private MaximizeResult TryCompleteMaximize(TrackingEntry entry, long expires,
        bool waitingForActivation, bool animateWindow, bool switchPending)
    {
        var hwnd = entry.Hwnd;
        if (!ReferenceEquals(_tracker.Get(hwnd), entry)
            || !NativeMethods.MatchesWindow(entry.Identity)
            || !NativeMethods.IsWindowVisible(hwnd) || NativeMethods.IsIconic(hwnd))
            return MaximizeResult.Cancel;
        // DWM may still be animating the switch. Avoid calling the Shell while
        // the window is cloaked, or while the initiating click is still held.
        if (!NativeMethods.TryGetCloakFlags(hwnd, out var cloak)) return MaximizeResult.Retry;
        if (cloak != 0) return MaximizeResult.Sliding;
        if (!NativeMethods.IsForegroundRoot(hwnd))
            return waitingForActivation ? MaximizeResult.Retry : MaximizeResult.Cancel;
        if ((NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0)
            return MaximizeResult.Retry;
        if (_vds.GetCurrentDesktopId() is not { } active) return MaximizeResult.Retry;
        // The first sample can precede the Shell updating its current desktop.
        if (switchPending && active == entry.OriginalDesktopId) return MaximizeResult.Retry;
        if (active != entry.TempDesktopId) return MaximizeResult.Cancel;
        if (ReadPinState(hwnd, includeApp: true) != false) return MaximizeResult.Cancel;
        if (_vds.GetDesktopIdForWindow(hwnd) is not { } desktop) return MaximizeResult.Retry;
        if (desktop != entry.TempDesktopId) return MaximizeResult.Cancel;

        // Shell queries can pump messages. Recheck ownership, input and placement
        // after them. A delayed ShowWindow would activate a background window.
        var current = NativeMethods.WINDOWPLACEMENT.Default;
        if (!IsMaximizePending(entry) || !ReferenceEquals(_tracker.Get(hwnd), entry)
            || !NativeMethods.MatchesWindow(entry.Identity)
            || !NativeMethods.IsForegroundRoot(hwnd) || !NativeMethods.IsWindowVisible(hwnd)
            || NativeMethods.IsIconic(hwnd)
            || (NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0
            || NativeMethods.IsMoveSizeActive(entry.Identity) || _tickCount() > expires)
            return MaximizeResult.Cancel;
        if (!NativeMethods.TryGetCloakFlags(hwnd, out cloak) || cloak != 0
            || !NativeMethods.GetWindowPlacement(hwnd, ref current)) return MaximizeResult.Retry;
        if (current.showCmd == NativeMethods.SW_MAXIMIZE) return MaximizeResult.Done;
        if (!SameBounds(current.rcNormalPosition, entry.OriginalPlacement.rcNormalPosition)) return MaximizeResult.Cancel;
        bool suppressed = !animateWindow && NativeMethods.GetTransitionsDisabled(hwnd) == false
            && NativeMethods.SetTransitionsDisabled(hwnd, true);
        try { NativeMethods.ShowWindow(hwnd, NativeMethods.SW_MAXIMIZE); }
        finally
        {
            if (suppressed && NativeMethods.MatchesWindow(entry.Identity)
                && !NativeMethods.SetTransitionsDisabled(hwnd, false))
                Trace.WriteLine("FullScreenManager: Could not restore window transitions.");
        }
        return MaximizeResult.Done;
    }

    internal void CancelMaximize(TrackingEntry entry)
    {
        if (!IsMaximizePending(entry)) return;
        _pendingMaximizes.Remove(entry.Hwnd, out var pending);
        pending.Timer.Dispose();
    }

    internal void ResetAfterExplorerRestart()
    {
        foreach (var pending in _pendingMaximizes.Values) pending.Timer.Dispose();
        _pendingMaximizes.Clear();
        _pendingCleanup.Clear();
        _tracker.ClearAll();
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
        if (ReferenceEquals(_tracker.Get(entry.Hwnd), entry) && !IsMaximizePending(entry))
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
        if (reason == CleanupReason.Restore) CancelMaximize(entry);
        var request = _pendingCleanup.GetValueOrDefault(hwnd);
        // Visibility observations must not replace a durable user or rollback request.
        if (request != null && ReferenceEquals(request.Entry, entry)
            && (request.Reason == CleanupReason.Rollback ||
                (request.Reason == CleanupReason.Restore && reason is CleanupReason.ObservedRestore or CleanupReason.Hidden)))
            return;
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
        return (foreground.IsValid && NativeMethods.IsMoveSizeActive(foreground))
            || (alive && foreground != entry.Identity && NativeMethods.IsMoveSizeActive(entry.Identity));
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
            if (!NativeMethods.TryGetCloakFlags(entry.Hwnd, out uint flags)
                || (flags != 0 && !(request.SwitchedBack && flags == 2))) // DWM_CLOAKED_SHELL after our own switch
                return false;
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
        bool SwitchBack(IVirtualDesktop fallback)
        {
            if (!_vds.SwitchToDesktop(fallback, _settings.AnimateDesktopSwitches)) return false;
            request.SwitchedBack = true;
            return true;
        }
        bool restore = request.Reason is CleanupReason.Restore or CleanupReason.ObservedRestore;
        if (!_vds.RemoveDesktop(entry.TempDesktopId, entry.OriginalDesktopId, out var currentBefore,
                () => CanRemove(request, afterLookup: true), restore ? SwitchBack : null))
        {
            // Count backoff from the end of a slow Shell failure.
            request.RetryAt = _tickCount() + 1000;
            return;
        }

        // Commit only after removal succeeded (or a successful enumeration found
        // it already absent). Explorer restart may have invalidated this entry.
        _pendingCleanup.Remove(entry.Hwnd);
        if (!_tracker.TryUntrack(entry)) return;
        CancelMaximize(entry);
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
        if (currentBefore == entry.TempDesktopId
            && (request.Reason == CleanupReason.Restore || NativeMethods.IsForegroundRoot(entry.Hwnd)))
        {
            if (request.Reason == CleanupReason.Restore) NativeMethods.SetForegroundWindow(entry.Hwnd);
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

    private bool? ReadPinState(IntPtr hwnd, bool includeApp = false)
    {
        var pinned = _vds.IsWindowPinned(hwnd, includeApp);
        if (pinned == null && _vds.ReconnectPinService())
            return _vds.IsWindowPinned(hwnd, includeApp);
        return pinned;
    }

    private void PinToggleCore(IntPtr hwnd)
    {
        if (!NativeMethods.IsWindow(hwnd))
        {
            Trace.WriteLine($"FullScreenManager: hwnd {hwnd} is not valid, ignoring pin toggle.");
            return;
        }

        string? processName = GetWindowLabel(hwnd);

        var message = ReadPinState(hwnd) switch
        {
            true => _vds.UnpinWindow(hwnd) ? "📌 Unpinned" : "⚠ Unpin Failed",
            false => _vds.PinWindow(hwnd) ? "📌 Pinned to All Desktops" : "⚠ Pin Failed",
            null => "⚠ Pin status unavailable"
        };
        NotificationOverlay.ShowNotification(message, processName ?? "", hwnd);
    }

    /// <summary>
    /// Label for a window: its own caption, else its process name.
    /// Process.MainWindowTitle enumerated every top-level window and took a full process
    /// snapshot on each call, and it named the process's main window rather than the one
    /// being moved. InternalGetWindowText reads the stored caption directly and never sends
    /// WM_GETTEXT, so a hung application cannot block the UI thread here.
    /// </summary>
    private static string? GetWindowLabel(IntPtr hwnd)
    {
        try
        {
            var buffer = new StringBuilder(256);
            int length = InternalGetWindowText(hwnd, buffer, buffer.Capacity);
            if (length > 0)
            {
                var title = buffer.ToString(0, Math.Min(length, buffer.Length)).Trim();
                if (title.Length > 0) return title;
            }

            NativeMethods.GetWindowThreadProcessId(hwnd, out int processId);
            using var process = Process.GetProcessById(processId);
            return process.ProcessName;
        }
        catch
        {
            return null; // Non-critical: the label is cosmetic.
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int InternalGetWindowText(IntPtr hwnd, StringBuilder text, int maxCount);
}
