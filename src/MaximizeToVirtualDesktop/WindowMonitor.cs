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

    // Allocate only for events that need UI delivery. A single delegate carries
    // the callback-time sample through BeginInvoke, in order with native clicks.
    private sealed class PostedEvent(WindowMonitor monitor, uint type, IntPtr hwnd)
    {
        public readonly uint Type = type;
        public readonly IntPtr Hwnd = hwnd;
        public WindowIdentity Window { get; init; }
        public TrackingEntry? Entry { get; init; }
        public AutomaticMaximizeSnapshot Sample { get; init; }
        public bool Trigger { get; init; }
        public bool CheckLayout { get; init; }
        public uint Time { get; set; }
        public void Deliver() => monitor.Deliver(this);
    }

    private PostedEvent? _lastPosted;
    private readonly Dictionary<IntPtr, PostedEvent> _queuedBaselines = new();
    private readonly Dictionary<WindowIdentity, PostedEvent> _observations = new();
    private readonly AutomaticMaximizePolicy _automatic = new();
    private (WindowIdentity Window, long Due)? _pendingLayout;
    private (WindowIdentity Window, uint Time)? _backgroundSnap;
    private bool ObserveLayouts => _settings.SnapLayoutMode == SnapLayoutMode.Automatic
        && _manager.CanObserveSnapLayout;
    private long _nextAdmissionLog;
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

        if (type == NativeMethods.EVENT_SYSTEM_FOREGROUND)
        {
            // Every activation starts a new epoch, including ineligible windows.
            var activation = NativeMethods.ReadAutomaticMaximizeSnapshot(NativeMethods.ReadWindowIdentity(hwnd));
            // Snap Assist may position its last selection just before activation.
            bool arranged = _backgroundSnap is { } recent && activation.Window == recent.Window
                && unchecked(eventTime - recent.Time) <= 500 && ObserveLayouts;
            _backgroundSnap = null;
            Post(new(this, type, hwnd)
            {
                Sample = activation,
                Window = activation.Window,
                Time = eventTime,
                CheckLayout = arranged && activation.Eligible && !activation.Maximized,
            });
            return;
        }

        var entry = _tracker.Get(hwnd);
        if (_backgroundSnap?.Window.Hwnd == hwnd
            && (type == NativeMethods.EVENT_OBJECT_DESTROY || IsVisibilityChange(type)))
            _backgroundSnap = null;
        if (type == NativeMethods.EVENT_OBJECT_DESTROY)
        {
            if (entry == null && !_automatic.IsBaselineWindow(hwnd)
                && !_queuedBaselines.ContainsKey(hwnd)
                && !_manager.NormalClicks.MayHaveIntent(hwnd)) return;
            if (entry != null) _manager.CancelMaximize(entry);
            Post(new(this, type, hwnd) { Entry = entry });
            return;
        }

        bool location = type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE;
        bool visibility = IsVisibilityChange(type);
        // Drop unrelated background noise, preserving invalidations of
        // foreground baselines still waiting for UI delivery.
        bool foregroundVisibility = false;
        if (entry == null && (location || visibility))
        {
            bool baseline = _automatic.IsBaselineWindow(hwnd) || _queuedBaselines.ContainsKey(hwnd);
            if (visibility)
            {
                foregroundVisibility = NativeMethods.IsForegroundRoot(hwnd);
                if (!baseline && !foregroundVisibility) return;
            }
            else if (!baseline && !_manager.NormalClicks.MayHaveIntent(hwnd)
                && !NativeMethods.IsForegroundRoot(hwnd))
            {
                if (ObserveLayouts && NativeMethods.IsWindowArranged(hwnd) && NativeMethods.IsTopLevelWindow(hwnd))
                    _backgroundSnap = (NativeMethods.ReadWindowIdentity(hwnd), eventTime);
                return;
            }
        }

        var window = NativeMethods.ReadWindowIdentity(hwnd);
        if (!window.IsValid || window.ProcessId == Environment.ProcessId
            || (entry != null && window != entry.Identity)
            || !NativeMethods.IsTopLevelWindow(hwnd)) return;

        if (visibility && entry != null)
        {
            // These out-of-context events arrive on the installing UI thread.
            // Invalidate before a nested Shell lookup resumes, not on the next post.
            _hidden.Forget(window);
            _manager.CancelHiddenCleanup(entry);
            _nextLifecycleScan = 0;
        }

        // A drag, or a maximize followed immediately by a restore, supersedes
        // the delayed ShowWindow even if the final normal bounds are unchanged.
        if (entry != null && _manager.IsMaximizePending(entry))
        {
            var placement = NativeMethods.WINDOWPLACEMENT.Default;
            if (type == NativeMethods.EVENT_SYSTEM_MOVESIZESTART
                || (location && NativeMethods.GetWindowPlacement(hwnd, ref placement)
                    && placement.showCmd == NativeMethods.SW_MAXIMIZE))
                _manager.CancelMaximize(entry);
        }

        // Only the latest placement is relevant to restore. Coalesce consecutive
        // tracked moves, never crossing a visibility/activation or admission event.
        if (location && entry != null && _lastPosted is { Type: NativeMethods.EVENT_OBJECT_LOCATIONCHANGE } move
            && ReferenceEquals(move.Entry, entry))
        {
            move.Time = eventTime;
            return;
        }

        // Capture untracked transitions individually: a normal and a maximized
        // state can both arrive before Reconcile runs. Move/size end only shortens
        // the debounce and does not need an eligibility snapshot.
        bool sample = entry == null && (location || type == NativeMethods.EVENT_SYSTEM_MOVESIZESTART
            || foregroundVisibility);
        bool trigger = false;
        if (location && entry == null && !_manager.IsBusy)
        {
            bool shift = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;
            trigger = _settings.InvertShiftClick ? !shift : shift;
        }
        var snapshot = sample ? NativeMethods.ReadAutomaticMaximizeSnapshot(window, validatedRoot: true) : default;
        bool checkLayout = entry == null && ObserveLayouts &&
            ((location && snapshot.Eligible && !snapshot.Maximized)
                || (type == NativeMethods.EVENT_SYSTEM_MOVESIZEEND && NativeMethods.IsForegroundRoot(hwnd)));
        if (checkLayout && location && _lastPosted is { CheckLayout: true } previous
            && previous.Type == type && previous.Window == window && !_manager.NormalClicks.MayHaveIntent(hwnd))
        {
            previous.Time = eventTime;
            return;
        }
        // Read every potentially relevant transition. An unchanged eligible
        // normal state has no effect if there is no click or queued invalidation.
        if (location && !checkLayout && snapshot.Eligible && !snapshot.Maximized
            && !_manager.NormalClicks.MayHaveIntent(hwnd)
            && (_lastPosted == null ? _automatic.IsKnownNormal(window)
                : _lastPosted.Type == type && _lastPosted.Sample.Eligible
                    && !_lastPosted.Sample.Maximized && _lastPosted.Window == window)) return;

        Post(new(this, type, hwnd)
        {
            Window = window,
            Time = eventTime,
            Entry = entry,
            Sample = snapshot,
            Trigger = trigger,
            CheckLayout = checkLayout,
        });
    }

    private static bool IsVisibilityChange(uint type)
        => type is NativeMethods.EVENT_OBJECT_SHOW or NativeMethods.EVENT_OBJECT_HIDE
            or NativeMethods.EVENT_OBJECT_CLOAKED or NativeMethods.EVENT_OBJECT_UNCLOAKED;

    private void Deliver(PostedEvent e)
    {
        if (_disposed) return;
        // A COM call can pump an earlier timer tick before this delegate runs.
        WakeFor(e);
        var hwnd = e.Hwnd;
        if (ReferenceEquals(_lastPosted, e)) _lastPosted = null;
        if (e.Sample.Eligible && ReferenceEquals(_queuedBaselines.GetValueOrDefault(hwnd), e))
            _queuedBaselines.Remove(hwnd);

        if (_pendingLayout is { } pending &&
            ((e.Type == NativeMethods.EVENT_SYSTEM_FOREGROUND && e.Sample.Window != pending.Window)
                || (hwnd == pending.Window.Hwnd && e.Type != NativeMethods.EVENT_SYSTEM_FOREGROUND)))
            _pendingLayout = null;
        if (e.CheckLayout && ObserveLayouts && !_tracker.IsTracked(hwnd))
        {
            long now = Environment.TickCount64;
            if (unchecked((uint)now - e.Time) <= 2000)
                _pendingLayout = (e.Window, now + _settings.SnapDelayMs);
        }

        if (e.Type == NativeMethods.EVENT_SYSTEM_FOREGROUND)
        {
            _automatic.Seed(e.Sample);
            return;
        }

        var entry = _tracker.Get(hwnd);
        if (e.Type == NativeMethods.EVENT_OBJECT_DESTROY)
        {
            _manager.NormalClicks.Forget(hwnd);
            _automatic.Forget(hwnd);
            if (entry != null && ReferenceEquals(entry, e.Entry))
                _destroyed[hwnd] = entry;
            return;
        }

        if (IsVisibilityChange(e.Type))
        {
            _automatic.Forget(hwnd);
            if (e.Sample.Eligible && entry == null) _automatic.Seed(e.Sample);

            return;
        }

        // A tracked event cannot become a new maximize if the old tracking
        // entry disappears before delivery, or restore its replacement.
        if (entry != null || e.Entry != null)
        {
            _automatic.Forget(hwnd);
            if (entry != null && entry.Identity == e.Window && ReferenceEquals(entry, e.Entry))
                _observations[e.Window] = e;
            return;
        }

        if (_manager.NormalClicks.HasIntent(hwnd)) _observations[e.Window] = e;
        if (e.Type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE)
        {
            bool nativeClick = _manager.NormalClicks.Observe(e.Window, e.Sample.Maximized, e.Time);
            _automatic.ObserveLocation(e.Sample, e.Trigger && !_manager.IsBusy && !nativeClick,
                e.Time, Environment.TickCount64);
            LogRejectedAutomaticSample(e.Sample);
        }
        else if (e.Type == NativeMethods.EVENT_SYSTEM_MOVESIZESTART)
        {
            if (e.Sample.Eligible) _automatic.Seed(e.Sample);
        }
        else if (e.Type == NativeMethods.EVENT_SYSTEM_MOVESIZEEND)
        {
            _automatic.MoveSizeEnded(e.Window, Environment.TickCount64);
        }
    }

    private bool InputLoopActive(WindowIdentity window)
        => (NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0
            || NativeMethods.IsMoveSizeActive(window);

    private bool HasQueuedWork => _observations.Count != 0 || _destroyed.Count != 0
        || _automatic.Pending != null || _pendingLayout != null;

    private void Reconcile()
    {
        if (_disposed || _reconciling) return;
        _reconciling = true;
        try
        {
            if (_manager.IsBusy) return;
            if (!HasQueuedWork)
            {
                long now = Environment.TickCount64;
                if (now < _nextLifecycleScan) return;
                if (_tracker.Count == 0 && !_manager.HasPendingCleanup)
                {
                    if (_hidden.HasCandidates) _hidden.RetainOnly(Array.Empty<WindowIdentity>());
                    _nextLifecycleScan = now + IdleIntervalMs;
                    return;
                }
            }

            if ((NativeMethods.GetAsyncKeyState(NativeMethods.VK_LBUTTON) & 0x8000) != 0) return;
            var foreground = NativeMethods.ReadWindowIdentity(NativeMethods.GetForegroundWindow());
            if (foreground.IsValid && NativeMethods.IsMoveSizeActive(foreground)) return;

            foreach (var pair in _destroyed.ToArray())
            {
                _destroyed.Remove(pair.Key);
                if (ReferenceEquals(_tracker.Get(pair.Key), pair.Value))
                    _manager.HandleWindowDestroyed(pair.Key);
            }

            foreach (var window in _observations.Keys.ToArray())
            {
                if (!_observations.Remove(window, out var observed)
                    || !ReferenceEquals(_tracker.Get(window.Hwnd), observed.Entry)
                    || !NativeMethods.MatchesWindow(window)) continue;

                // A newly tracked window may still be waiting for its delayed
                // maximize. Keep the observation and re-read the final placement.
                if (observed.Entry != null && _manager.IsMaximizePending(observed.Entry))
                {
                    _observations.TryAdd(window, observed);
                    continue;
                }

                var placement = NativeMethods.WINDOWPLACEMENT.Default;
                if (!NativeMethods.GetWindowPlacement(window.Hwnd, ref placement)) continue;
                bool maximized = placement.showCmd == NativeMethods.SW_MAXIMIZE;
                _manager.NormalClicks.Observe(window, maximized, observed.Time);
                if (observed.Entry == null || observed.Entry.IsSnapLayout || maximized) continue;
                if (InputLoopActive(window))
                {
                    _observations.TryAdd(window, observed);
                    continue;
                }
                // A hide may change showCmd too. Keep it on the debounced hide path.
                if (NativeMethods.IsWindowVisible(window.Hwnd))
                    _manager.RestoreObserved(observed.Entry);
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
            if (_pendingLayout is { } layout && scanStart >= layout.Due)
            {
                _pendingLayout = null;
                if (ObserveLayouts && scanStart - layout.Due <= 2000 && foreground == layout.Window
                    && !_tracker.IsTracked(foreground.Hwnd)
                    && NativeMethods.ReadAutomaticMaximizeSnapshot(foreground) is { Eligible: true, Maximized: false })
                    _manager.MoveSnapLayout(foreground);
            }
            if (scanStart >= _nextLifecycleScan)
            {
                _nextLifecycleScan = scanStart + IdleIntervalMs;
                var entries = _tracker.GetAll();
                if (_hidden.HasCandidates) _hidden.RetainOnly(entries.Select(e => e.Identity));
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
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"WindowMonitor: Reconciliation failed: {ex}");
        }
        finally
        {
            _reconciling = false;
            ScheduleTick(HasQueuedWork);
        }
    }

    private void LogRejectedAutomaticSample(AutomaticMaximizeSnapshot sample)
    {
        if (!sample.Maximized || sample.Eligible || Environment.TickCount64 < _nextAdmissionLog) return;
        _nextAdmissionLog = Environment.TickCount64 + 1000;
        // Rate-limited diagnostics contain HWND/PID/TID, not window titles or documents.
        Trace.WriteLine($"WindowMonitor: Rejected auto-maximize hwnd={sample.Window.Hwnd} "
            + $"pid={sample.Window.ProcessId} tid={sample.Window.ThreadId} reason={sample.Reason}");
    }

    private void ScheduleTick(bool active)
    {
        // Changing a running WinForms timer's interval restarts it. A short
        // burst just before a lifecycle scan must not postpone it another second.
        int interval = active ? ActiveIntervalMs : IdleIntervalMs;
        long remaining = _nextLifecycleScan - Environment.TickCount64;
        if (remaining <= 0) interval = ActiveIntervalMs; // Input or a COM call deferred a due scan.
        else if (remaining < interval) interval = (int)remaining;
        if (!_disposed && _timer.Interval != interval) _timer.Interval = interval;
    }

    private void WakeFor(PostedEvent e)
    {
        if (_timer.Interval <= ActiveIntervalMs) return;
        if (e.Entry != null || e.CheckLayout || e.Type == NativeMethods.EVENT_OBJECT_LOCATIONCHANGE
            || e.Type == NativeMethods.EVENT_SYSTEM_MOVESIZEEND || _manager.NormalClicks.HasIntent(e.Hwnd))
            ScheduleTick(active: true);
    }

    private void Post(PostedEvent e)
    {
        if (_disposed || _syncControl.IsDisposed || !_syncControl.IsHandleCreated) return;
        try
        {
            _syncControl.BeginInvoke((Action)e.Deliver);
            _lastPosted = e;
            if (e.Sample.Eligible) _queuedBaselines[e.Hwnd] = e;

            // WinEvents arrive on the UI thread that installed the hooks.
            WakeFor(e);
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
        _pendingLayout = null;
        _backgroundSnap = null;
        _automatic.Reset();
        _lastPosted = null;
        _queuedBaselines.Clear();
        _destroyed.Clear();
    }
}
