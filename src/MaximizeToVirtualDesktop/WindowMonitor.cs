using System.Diagnostics;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

/// <summary>
/// Records WinEvents and reconciles them on the UI message loop, outside input hooks.
/// </summary>
internal sealed class WindowMonitor : IDisposable
{
    private readonly FullScreenManager _manager;
    private readonly FullScreenTracker _tracker;
    private readonly Control _syncControl;
    private readonly AppSettings _settings;
    private readonly NativeMethods.WinEventProc _eventProc;
    private readonly List<IntPtr> _hooks = new();
    // Poll quickly only while there is queued work; otherwise wake once a second for the
    // lifecycle scan. A 100 ms timer that never stops costs 10 wakeups/s on an idle machine.
    private const int ActiveIntervalMs = 100;
    private const int IdleIntervalMs = 1000;
    private readonly System.Windows.Forms.Timer _timer;
    private bool _disposed;
    private bool _reconciling;
    private long _nextLifecycleScan;
    private readonly HiddenWindowPolicy _hidden = new();
    private readonly Dictionary<IntPtr, TrackingEntry> _hideInvalidations = new();

    private readonly record struct Observation(WindowIdentity Window, uint Time,
        bool Trigger, bool DuringOperation);
    private readonly Dictionary<WindowIdentity, Observation> _observations = new();
    private readonly AutomaticMaximizePolicy _automatic = new();
    private long _nextAdmissionLog;
    private readonly Dictionary<WindowIdentity, TrackingEntry> _pendingRestore = new();
    private readonly Dictionary<IntPtr, TrackingEntry> _destroyed = new();

    public WindowMonitor(FullScreenManager manager, FullScreenTracker tracker,
        Control syncControl, AppSettings settings)
    {
        _manager = manager;
        _tracker = tracker;
        _syncControl = syncControl;
        _settings = settings;
        _eventProc = OnWinEvent;
        _timer = new System.Windows.Forms.Timer { Interval = ActiveIntervalMs };
        _timer.Tick += (_, _) => Reconcile();
    }

    public void Start()
    {
        if (_disposed || _hooks.Count != 0) return;
        AddHook(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, NativeMethods.EVENT_OBJECT_LOCATIONCHANGE);
        AddHook(NativeMethods.EVENT_SYSTEM_MOVESIZESTART, NativeMethods.EVENT_SYSTEM_MOVESIZEEND);
        AddHook(NativeMethods.EVENT_OBJECT_DESTROY, NativeMethods.EVENT_OBJECT_DESTROY);
        AddHook(NativeMethods.EVENT_OBJECT_SHOW, NativeMethods.EVENT_OBJECT_HIDE);
        if (_hooks.Any(h => h == IntPtr.Zero))
        {
            UnhookAll();
            Trace.WriteLine("WindowMonitor: Failed to install WinEvent hooks.");
            return;
        }
        // Foreground changes and visibility transitions invalidate previous intent.
        AddHook(NativeMethods.EVENT_SYSTEM_FOREGROUND, NativeMethods.EVENT_SYSTEM_FOREGROUND);
        AddHook(NativeMethods.EVENT_OBJECT_CLOAKED, NativeMethods.EVENT_OBJECT_UNCLOAKED);
        if (_hooks.Any(h => h == IntPtr.Zero))
        {
            UnhookAll();
            Trace.WriteLine("WindowMonitor: Failed to install admission hooks.");
            return;
        }
        _automatic.Seed(NativeMethods.ReadAutomaticMaximizeSnapshot(
            NativeMethods.ReadWindowIdentity(NativeMethods.GetForegroundWindow())));
        _timer.Start();
    }

    private void AddHook(uint first, uint last)
        => _hooks.Add(NativeMethods.SetWinEventHook(first, last, IntPtr.Zero, _eventProc,
            0, 0, NativeMethods.WINEVENT_OUTOFCONTEXT));

    private void OnWinEvent(IntPtr hook, uint type, IntPtr hwnd,
        int idObject, int idChild, uint eventThread, uint eventTime)
    {
        if (_disposed || idObject != NativeMethods.OBJID_WINDOW || idChild != 0
            || (hwnd == IntPtr.Zero && type != NativeMethods.EVENT_SYSTEM_FOREGROUND)) return;

        // Every foreground transition starts a new observation epoch, even when
        // focus goes to MVD, the shell, or a window that is otherwise ineligible.
        if (type == NativeMethods.EVENT_SYSTEM_FOREGROUND)
        {
            var activation = NativeMethods.ReadAutomaticMaximizeSnapshot(
                NativeMethods.ReadWindowIdentity(hwnd));
            Post(() => _automatic.Seed(activation));
            return;
        }

        if (type == NativeMethods.EVENT_OBJECT_DESTROY)
        {
            var entry = _tracker.Get(hwnd);
            Post(() =>
            {
                _manager.NormalClicks.Forget(hwnd);
                _automatic.Forget(hwnd);
                if (entry != null && ReferenceEquals(_tracker.Get(hwnd), entry))
                    _destroyed[hwnd] = entry;
            });
            return;
        }

        // LOCATIONCHANGE fires for every move/resize of every window in the session.
        // Most of it cannot matter: the window is not tracked, has no recorded native
        // click, is not the admission baseline, and is not foreground (so the snapshot
        // below would only report it ineligible, and forgetting a non-baseline window is
        // a no-op). Drop it before the snapshot (~15 Win32/DWM calls) and the UI post.
        if (type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE
            && !_tracker.IsTracked(hwnd)
            && !_manager.NormalClicks.HasIntent(hwnd)
            && !_automatic.IsBaselineWindow(hwnd)
            && !NativeMethods.IsForegroundRoot(hwnd)) return;

        var window = NativeMethods.ReadWindowIdentity(hwnd);
        if (!window.IsValid || window.ProcessId == Environment.ProcessId
            || !NativeMethods.IsTopLevelWindow(hwnd)) return;
        bool shift = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;
        var observation = new Observation(window, eventTime,
            _settings.InvertShiftClick ? !shift : shift, _manager.IsBusy);
        // Snapshot now, rather than reading only when the debounce timer runs.
        // Several WinEvents can otherwise collapse into one already-maximized state.
        var automaticSample = NativeMethods.ReadAutomaticMaximizeSnapshot(window);
        Post(() =>
        {
            bool shown = type == NativeMethods.EVENT_OBJECT_SHOW;
            bool hidden = type == NativeMethods.EVENT_OBJECT_HIDE;
            bool cloakChanged = type == NativeMethods.EVENT_OBJECT_CLOAKED
                || type == NativeMethods.EVENT_OBJECT_UNCLOAKED;
            if (shown || hidden || cloakChanged)
            {
                _automatic.Forget(hwnd);
                if (automaticSample.Eligible && !_tracker.IsTracked(hwnd))
                    _automatic.Seed(automaticSample);
            }
            if (shown || hidden)
            {
                // Neither event means destruction; both invalidate stale hide decisions.
                _hidden.Forget(window);
                var entry = _tracker.Get(window.Hwnd);
                if (entry != null) _hideInvalidations[window.Hwnd] = entry;
                _nextLifecycleScan = 0;
                return;
            }
            if (cloakChanged) return;
            // Restore/close tracking is intentionally NOT filtered by foreground
            // admission: a tracked background window must still be cleaned up.
            // Reconcile only acts on observations of tracked windows or windows with a
            // recorded native click; do not queue (and later re-read) anything else.
            if (_tracker.IsTracked(hwnd) || _manager.NormalClicks.HasIntent(hwnd))
                _observations[window] = observation;
            if (_tracker.IsTracked(hwnd))
            {
                _automatic.Forget(hwnd);
                return;
            }
            if (type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE)
            {
                bool nativeClick = _manager.NormalClicks.Observe(window,
                    automaticSample.Maximized, eventTime);
                _automatic.ObserveLocation(automaticSample,
                    observation.Trigger && !observation.DuringOperation
                        && !_manager.IsBusy && !nativeClick,
                    eventTime, Environment.TickCount64);
                LogRejectedAutomaticSample(automaticSample);
            }
            else if (type == NativeMethods.EVENT_SYSTEM_MOVESIZESTART)
            {
                if (automaticSample.Eligible) _automatic.Seed(automaticSample);
            }
            else if (type == NativeMethods.EVENT_SYSTEM_MOVESIZEEND)
            {
                _automatic.MoveSizeEnded(window, Environment.TickCount64);
            }
        });
    }

    private bool InputLoopActive(WindowIdentity window)
        => (NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0
            || NativeMethods.IsMoveSizeActive(window);

    private void Reconcile()
    {
        if (_disposed || _manager.IsBusy || _reconciling) return;
        var foreground = NativeMethods.ReadWindowIdentity(NativeMethods.GetForegroundWindow());
        if ((NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0
            || (foreground.IsValid && NativeMethods.IsMoveSizeActive(foreground))) return;
        _reconciling = true;
        try
        {
            foreach (var entry in _hideInvalidations.Values.ToArray())
                _manager.CancelHiddenCleanup(entry);
            _hideInvalidations.Clear();
            foreach (var pair in _destroyed.ToArray())
            {
                _destroyed.Remove(pair.Key);
                if (ReferenceEquals(_tracker.Get(pair.Key), pair.Value))
                    _manager.HandleWindowDestroyed(pair.Key);
            }

            foreach (var pair in _observations.ToArray())
            {
                _observations.Remove(pair.Key);
                var observed = pair.Value;
                var window = observed.Window;
                if (!NativeMethods.MatchesWindow(window)) continue;
                var placement = NativeMethods.WINDOWPLACEMENT.Default;
                if (!NativeMethods.GetWindowPlacement(window.Hwnd, ref placement)) continue;
                bool maximized = placement.showCmd == NativeMethods.SW_MAXIMIZE;
                _manager.NormalClicks.Observe(window, maximized, observed.Time);
                var entry = _tracker.Get(window.Hwnd);
                if (entry != null)
                {
                    if (!maximized) _pendingRestore[window] = entry;
                    else _pendingRestore.Remove(window);
                    continue;
                }
                // Automatic admission was decided from callback-time snapshots.
                // Reading a maximized placement here cannot create new intent.
            }

            foreach (var pair in _pendingRestore.ToArray())
            {
                var window = pair.Key;
                if (!ReferenceEquals(_tracker.Get(window.Hwnd), pair.Value)
                    || !NativeMethods.MatchesWindow(window))
                {
                    _pendingRestore.Remove(window);
                    continue;
                }
                if (InputLoopActive(window)) continue;
                var placement = NativeMethods.WINDOWPLACEMENT.Default;
                if (!NativeMethods.GetWindowPlacement(window.Hwnd, ref placement)) continue;
                _pendingRestore.Remove(window);
                // A hide may change showCmd too. Keep it on the debounced hide path.
                if (!NativeMethods.IsWindowVisible(window.Hwnd)) continue;
                if (placement.showCmd != NativeMethods.SW_MAXIMIZE)
                    _manager.RestoreObserved(pair.Value);
            }

            if (_automatic.Pending is { } pending)
            {
                var current = NativeMethods.ReadAutomaticMaximizeSnapshot(pending.Window);
                bool allowed = !_tracker.IsTracked(pending.Window.Hwnd)
                    && !_manager.NormalClicks.Observe(pending.Window, current.Maximized, pending.EventTime);
                if (_automatic.TryTake(current, allowed, InputLoopActive(pending.Window),
                    Environment.TickCount64, out var accepted))
                {
                    Trace.WriteLine($"WindowMonitor: Admitted auto-maximize hwnd={accepted.Window.Hwnd} "
                        + $"pid={accepted.Window.ProcessId} tid={accepted.Window.ThreadId} "
                        + "reason=observed-foreground-maximize-transition");
                    _manager.MaximizeToDesktop(accepted.Window.Hwnd);
                }
                else LogRejectedAutomaticSample(current);
            }

            long scanStart = Environment.TickCount64;
            if (scanStart >= _nextLifecycleScan)
            {
                _nextLifecycleScan = scanStart + IdleIntervalMs;
                var entries = _tracker.GetAll();
                _hidden.RetainOnly(entries.Select(e => e.Identity));
                Guid? currentDuringScan = null;
                foreach (var entry in entries)
                {
                    if (!ReferenceEquals(_tracker.Get(entry.Hwnd), entry)) continue;
                    if (!NativeMethods.MatchesWindow(entry.Identity))
                    {
                        _manager.HandleWindowDestroyed(entry.Hwnd);
                        continue;
                    }
                    bool candidate = _manager.IsHiddenCandidate(entry, ref currentDuringScan);
                    if (!ReferenceEquals(_tracker.Get(entry.Hwnd), entry)) continue;
                    if (_hidden.Observe(entry.Identity, entry.TempDesktopId, candidate, Environment.TickCount64))
                        _manager.HandleWindowHidden(entry.Hwnd);
                }
                _manager.RetryPendingCleanup(scanStart);
            }

            bool idle = _observations.Count == 0 && _pendingRestore.Count == 0
                && _destroyed.Count == 0 && _hideInvalidations.Count == 0
                && _automatic.Pending is null;
            SetTimerInterval(idle ? IdleIntervalMs : ActiveIntervalMs);
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"WindowMonitor: Reconciliation failed: {ex}");
        }
        finally { _reconciling = false; }
    }

    private void LogRejectedAutomaticSample(AutomaticMaximizeSnapshot sample)
    {
        if (!sample.Maximized || sample.Eligible || Environment.TickCount64 < _nextAdmissionLog) return;
        _nextAdmissionLog = Environment.TickCount64 + 1000;
        // Rate-limited diagnostics contain HWND/PID/TID, not window titles or documents.
        Trace.WriteLine($"WindowMonitor: Rejected auto-maximize hwnd={sample.Window.Hwnd} "
            + $"pid={sample.Window.ProcessId} tid={sample.Window.ThreadId} reason={sample.Reason}");
    }

    private void SetTimerInterval(int interval)
    {
        // Changing a running WinForms timer's interval restarts it; only do so on change.
        if (!_disposed && _timer.Interval != interval) _timer.Interval = interval;
    }

    private void Post(Action action)
    {
        if (_disposed || _syncControl.IsDisposed || !_syncControl.IsHandleCreated) return;
        try
        {
            _syncControl.BeginInvoke(() => { if (!_disposed) action(); });
            // WinEvent callbacks run on the UI thread that installed the hooks.
            SetTimerInterval(ActiveIntervalMs);
        }
        catch (InvalidOperationException) { /* The control is shutting down. */ }
    }

    private void UnhookAll()
    {
        foreach (var hook in _hooks)
            if (hook != IntPtr.Zero) NativeMethods.UnhookWinEvent(hook);
        _hooks.Clear();
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _timer.Stop();
        _timer.Dispose();
        UnhookAll();
        _observations.Clear();
        _automatic.Reset();
        _pendingRestore.Clear();
        _destroyed.Clear();
        _hideInvalidations.Clear();
    }
}
