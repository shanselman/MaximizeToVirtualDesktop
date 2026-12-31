using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;
using Timer = System.Windows.Forms.Timer;

int assertions = 0;
void Check(bool condition, string name)
{
    assertions++;
    if (!condition) throw new InvalidOperationException(name);
}
var a = new WindowIdentity((IntPtr)100, 200, 300);
var b = new WindowIdentity((IntPtr)101, 201, 301);
AutomaticMaximizeSnapshot Normal(WindowIdentity w) => new(w, false, true, "eligible");
AutomaticMaximizeSnapshot Max(WindowIdentity w) => Normal(w) with { Maximized = true };
var p = new AutomaticMaximizePolicy();
p.ObserveLocation(Max(a), true, 100, 100);
Check(p.Pending is null, "First observation already maximized must only establish baseline");
p.ObserveLocation(Max(a), true, 101, 101);
Check(p.Pending is null, "Repeated LOCATIONCHANGE of maximized window is not a transition");
p.Seed(Normal(a));
p.ObserveLocation(Max(a), true, 200, 200);
Check(p.Pending is not null, "Eligible normal -> max transition queues one request");
Check(!p.TryTake(Max(a), true, false, 399, out _), "Debounce has not elapsed");
Check(p.TryTake(Max(a), true, false, 400, out var accepted) && accepted.Window == a, "Admit verified foreground transition");
Check(!p.TryTake(Max(a), true, false, 401, out _), "Request is consumed exactly once");
p.ObserveLocation(Max(a), true, 402, 402);
Check(p.Pending is null, "Repeated max after consumption does not recreate desktop");
foreach (string reason in new[] { "hidden", "cloaked:0x1", "cloaked:0x2", "cloaked:0x4", "cloak-unavailable",
    "not-foreground", "shell-window", "tool-or-noactivate", "invalid-identity", "minimized" })
{
    p.Seed(Normal(a));
    p.ObserveLocation(Max(a) with { Eligible = false, Reason = reason }, true, 1000, 1000);
    Check(p.Pending is null, $"Reject at observation: {reason}");
    p.Seed(Normal(a));
    p.ObserveLocation(Max(a), true, 1000, 1000);
    Check(!p.TryTake(Max(a) with { Eligible = false, Reason = reason }, true, false, 1200, out _),
        $"Reject changed state at execution: {reason}");
}
p.Seed(Normal(a));
p.ObserveLocation(Max(a), false, 2000, 2000);
p.ObserveLocation(Max(a), true, 2001, 2001);
Check(p.Pending is null, "A native/busy/disabled maximize cannot be reinterpreted by a later event");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 3000, 3000);
p.Seed(Max(b)); p.Seed(Max(a));
p.ObserveLocation(Max(a), true, 3001, 3001);
Check(p.Pending is null, "Switch-away-and-back invalidates the old transition");
p.Seed(Normal(a)); p.ObserveLocation(Max(b), true, 4000, 4000);
Check(p.Pending is null, "A different foreground window does not inherit baseline");
p.Seed(Normal(a)); p.ObserveLocation(Max(a with { ProcessId = 202 }), true, 4001, 4001);
Check(p.Pending is null, "PID reuse does not inherit baseline");
p.Seed(Normal(a)); p.ObserveLocation(Max(a with { ThreadId = 302 }), true, 4002, 4002);
Check(p.Pending is null, "TID reuse does not inherit baseline");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 5000, 5000);
p.Forget(a.Hwnd); p.Seed(Max(a)); p.ObserveLocation(Max(a), true, 5001, 5001);
Check(p.Pending is null, "HIDE/SHOW or cloak/uncloak resets baseline without triggering");
p.Seed(Normal(a)); p.ObserveLocation(Max(b) with { Eligible = false }, true, 5002, 5002);
p.ObserveLocation(Max(a), true, 5003, 5003);
Check(p.Pending is not null, "Unrelated background noise does not lose foreground baseline");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 6000, 6000);
Check(!p.TryTake(Max(a), true, false, 8001, out _) && p.Pending is null, "Pending request expires");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 100, 8100);
Check(p.Pending is null, "Stale WinEvent does not authorize creation");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, uint.MaxValue - 5, (long)uint.MaxValue + 5);
Check(p.Pending is not null, "WinEvent tick-count wrap is handled");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 9000, 9000);
Check(!p.TryTake(Max(a), true, true, 9200, out _) && p.Pending is not null, "Active move/size waits");
Check(p.TryTake(Max(a), true, false, 9201, out _), "Request resumes after move/size");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 10000, 10000);
p.MoveSizeEnded(a, 10001);
Check(p.TryTake(Max(a), true, false, 10001, out _), "Move/size end may shorten debounce");
p.Seed(Normal(a)); p.ObserveLocation(Max(a), true, 11000, 11000);
Check(!p.TryTake(Max(a), false, false, 11200, out _), "New explicit/native intent cancels pending auto request");

// Production WindowMonitor integration through fake WinEvents and UI queue.
void Scenario(Action<Control, FullScreenManager, FullScreenTracker> body, bool initialMaximized = false)
{
    TestEnvironment.TickCount64 = 10_000;
    NativeMethods.Reset();
    NativeMethods.Windows[a.Hwnd] = initialMaximized ? Max(a) : Normal(a);
    NativeMethods.Foreground = a.Hwnd;
    var ui = new Control();
    var manager = new FullScreenManager();
    var tracker = new FullScreenTracker(() => manager.SetLifecycleChecks(true));
    using var monitor = new WindowMonitor(manager, tracker, ui, new AppSettings());
    monitor.Start();
    body(ui, manager, tracker);
}
int AdvanceMonitor(int milliseconds)
{
    long end = TestEnvironment.TickCount64 + milliseconds;
    int ticks = 0;
    while (Timer.Running && Timer.NextTick <= end)
    {
        if (Timer.NextTick <= TestEnvironment.TickCount64)
            throw new InvalidOperationException("Monitor timer did not advance");
        TestEnvironment.TickCount64 = Timer.NextTick;
        Timer.FireAll();
        ticks++;
    }
    TestEnvironment.TickCount64 = end;
    return ticks;
}
void Ready(Control ui, WindowIdentity window)
{
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_MOVESIZEEND, window.Hwnd);
    ui.Drain();
    Timer.FireAll();
}
void QueueNativeClick(Control ui, FullScreenManager manager, WindowIdentity window, bool maximized)
{
    var time = (uint)Environment.TickCount64;
    manager.NormalClicks.BeginPost();
    ui.BeginInvoke(() =>
    {
        manager.NormalClicks.EndPost();
        manager.NormalClicks.Remember(window, time, maximized);
    });
}
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.SequenceEqual(new[] { a.Hwnd }), "Monitor admits eligible foreground transition");
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 1, "Monitor ignores repeated max location events");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Startup with already-maximized foreground does not create desktop");
}, initialMaximized: true);
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Max(b); // Represents a background/pre-existing Settings-like window.
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Ready(ui, b);
    Check(manager.Maximized.Count == 0, "Visible maximized background window is rejected");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[a.Hwnd] = Max(a) with { Eligible = false, Reason = "cloaked:0x2" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "WS_VISIBLE-like but cloaked foreground is rejected");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    NativeMethods.Windows[a.Hwnd] = Max(a) with { Eligible = false, Reason = "hidden" };
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Hide after queuing is rejected at execution");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    NativeMethods.Windows[a.Hwnd] = Max(a) with { Eligible = false, Reason = "hidden" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_HIDE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_SHOW, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "HIDE/SHOW between timer ticks invalidates old intent");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    NativeMethods.Foreground = IntPtr.Zero;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_FOREGROUND, IntPtr.Zero);
    NativeMethods.Foreground = a.Hwnd;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_FOREGROUND, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Foreground epoch change cancels pending maximize");
});
Scenario((ui, manager, tracker) =>
{
    manager.NormalClicks.Remember(a, unchecked((uint)Environment.TickCount64), false);
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Ordinary maximize click stays ordinary");
});
Scenario((ui, manager, tracker) =>
{
    manager.IsBusy = true;
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain(); manager.IsBusy = false;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Own operation's events cannot trigger another automatic move");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain(); Timer.FireAll();
    Check(manager.Restored.Contains(b.Hwnd), "Tracked background restore is not blocked by admission filter");
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_DESTROY, b.Hwnd);
    ui.Drain(); Timer.FireAll();
    Check(manager.Destroyed.Contains(b.Hwnd), "Tracked background destruction remains handled");
});
Scenario((ui, manager, tracker) =>
{
    var hidden = Max(b) with { Eligible = false, Reason = "hidden" };
    NativeMethods.Windows[b.Hwnd] = hidden;
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    Timer.FireAll();
    Check(manager.Hidden.Count == 0, "The first hidden sample starts the debounce");

    // Both events happen between lifecycle scans while the same HWND remains hidden.
    TestEnvironment.TickCount64 += 100;
    NativeMethods.Windows[b.Hwnd] = hidden with { Reason = "cloaked:0x2" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_CLOAKED, b.Hwnd);
    TestEnvironment.TickCount64 += 850;
    NativeMethods.Windows[b.Hwnd] = hidden;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_UNCLOAKED, b.Hwnd);
    ui.Drain();
    TestEnvironment.TickCount64 += 50;
    Timer.FireAll();
    Check(manager.Hidden.Count == 0, "Cloaking interrupted the previous hidden interval");
    TestEnvironment.TickCount64 += 1000;
    Timer.FireAll();
    Check(manager.Hidden.SequenceEqual(new[] { b.Hwnd }), "Sustained hiding after uncloak still triggers cleanup");
});
Scenario((ui, manager, tracker) =>
{
    var entry = new TrackingEntry(b, Guid.NewGuid());
    tracker.Entries[b.Hwnd] = entry;
    manager.PendingHiddenCleanup = entry; // A previous removal failed and is due for retry.
    NativeMethods.LeftDown = true;
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_SHOW, b.Hwnd);
    NativeMethods.Windows[b.Hwnd] = Max(b) with { Eligible = false, Reason = "hidden" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_HIDE, b.Hwnd);
    Check(manager.PendingHiddenCleanup is null, "SHOW/HIDE cancels the old retry before posted work runs");
    ui.Drain();
    Timer.FireAll(); // Reconcile is blocked by the pressed mouse button.
    Check(manager.PendingHiddenCleanup is null, "SHOW/HIDE cancels the old retry even during input");
    NativeMethods.LeftDown = false;
    manager.RetryPendingCleanup(Environment.TickCount64); // Tray timer before the next monitor tick.
    Check(manager.Hidden.Count == 0, "Independent cleanup cannot reuse the previous hidden interval");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Check(ui.Pending == 0, "Untracked background location noise is dropped before any UI work");
    NativeMethods.Foreground = b.Hwnd;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Check(ui.Pending == 1, "Foreground window location changes are still observed");
});
Scenario((ui, manager, tracker) =>
{
    Timer.FireAll();
    Check(!Timer.Running, "The monitor does not poll before the first window or event");
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(Timer.Running && Timer.LastInterval == 100, "New work restores the fast cadence");
    Timer.FireAll(); // Simulate a nested message loop before the posted callback runs.
    Check(!Timer.Running, "An early timer tick can go idle before delivery");
    ui.Drain(); Timer.FireAll();
    Check(Timer.Running && Timer.LastInterval == 100 && manager.Maximized.Count == 0,
        "A not-yet-due admission keeps the fast cadence");
    Ready(ui, a);
    Check(manager.Maximized.Count == 1 && !Timer.Running,
        "Completed work with no tracked window stops the timer");
});
Scenario((ui, manager, tracker) =>
{
    Check(AdvanceMonitor(3_600_000) == 0, "No monitor ticks in an idle hour");
    NativeMethods.Windows[b.Hwnd] = Max(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    Check(AdvanceMonitor(100) == 1 && Timer.LastInterval == 1000 && manager.CleanupScans == 1,
        "Hotkey tracking restarts lifecycle scans without a WinEvent");
    Check(AdvanceMonitor(60_000) == 60 && manager.CleanupScans == 61,
        "Tracking keeps one lifecycle scan per second after the first tick");
    tracker.Entries.Clear();
    manager.SetLifecycleChecks(false);
    Check(!Timer.Running, "Releasing the last window stops lifecycle scans immediately");
    Check(AdvanceMonitor(3_600_000) == 0, "No monitor ticks in the hour after release");
});
Scenario((ui, manager, tracker) =>
{
    var entry = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    tracker.Entries[b.Hwnd] = entry;
    int snapshots = NativeMethods.Snapshots;
    for (int i = 0; i < 100; i++)
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Check(ui.Pending == 1 && NativeMethods.Snapshots == snapshots,
        "A tracked move burst uses one post and no eligibility snapshots");
    tracker.Entries[b.Hwnd] = entry with { TempDesktopId = Guid.NewGuid() };
    ui.Drain(); Timer.FireAll();
    Check(manager.Restored.Count == 0, "Queued movement cannot restore a replacement tracking entry");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain();
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    Timer.FireAll();
    Check(manager.Restored.Count == 0, "Reconcile cannot restore an entry replaced after UI delivery");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    var entry = tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    manager.PendingMaximize = entry;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain(); Timer.FireAll();
    Check(manager.Restored.Count == 0 && Timer.LastInterval == 100,
        "An in-progress maximize defers the normal placement decision");
    manager.PendingMaximize = null;
    NativeMethods.Windows[b.Hwnd] = Max(b);
    Timer.FireAll();
    Check(manager.Restored.Count == 0 && Timer.LastInterval == 1000,
        "The completed maximize cancels the deferred restore");
    manager.PendingMaximize = entry;
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain(); Timer.FireAll();
    manager.PendingMaximize = null;
    Timer.FireAll();
    Check(manager.Restored.SequenceEqual(new[] { b.Hwnd }),
        "Canceled maximize still cleans up a window that remains normal");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    Timer.FireAll();
    int snapshots = NativeMethods.Snapshots;
    foreach (var kind in new[] { NativeMethods.EVENT_OBJECT_SHOW, NativeMethods.EVENT_OBJECT_HIDE,
        NativeMethods.EVENT_OBJECT_CLOAKED, NativeMethods.EVENT_OBJECT_UNCLOAKED })
        NativeMethods.Fire(kind, b.Hwnd);
    Check(ui.Pending == 0 && Timer.LastInterval == 1000 && NativeMethods.Snapshots == snapshots,
        "Unrelated visibility events do not wake the monitor or require admission snapshots");
    NativeMethods.Foreground = b.Hwnd;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_FOREGROUND, b.Hwnd);
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    NativeMethods.Foreground = a.Hwnd;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_HIDE, b.Hwnd);
    NativeMethods.Foreground = b.Hwnd;
    Ready(ui, b);
    Check(manager.Maximized.Count == 0,
        "Background hide invalidates an earlier foreground transition waiting in the UI queue");
});
Scenario((ui, manager, tracker) =>
{
    int reads = NativeMethods.ForegroundReads;
    Timer.FireAll();
    TestEnvironment.TickCount64 += 1000;
    Timer.FireAll();
    Check(NativeMethods.ForegroundReads == reads && manager.CleanupScans == 0,
        "An empty monitor avoids input queries and cleanup scans");
    manager.PendingHiddenCleanup = new TrackingEntry(b, Guid.NewGuid());
    TestEnvironment.TickCount64 += 1000;
    Timer.FireAll();
    Check(manager.CleanupScans == 1, "Pending cleanup is processed after the tracker is cleared");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Max(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    Timer.FireAll();
    long due = Timer.NextTick;
    TestEnvironment.TickCount64 += 850;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain();
    Check(Timer.NextTick == due - 50, "A tracked move at 850ms brings the next tick forward");
    TestEnvironment.TickCount64 += 100;
    Timer.FireAll();
    Check(manager.CleanupScans == 1 && Timer.NextTick == due,
        "Finishing work at 950ms preserves the original 1000ms scan deadline");
    TestEnvironment.TickCount64 += 20;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain();
    Check(Timer.NextTick == due, "New work cannot postpone an earlier scheduled scan");
    TestEnvironment.TickCount64 = due;
    NativeMethods.Windows.Remove(b.Hwnd);
    Timer.FireAll();
    Check(manager.CleanupScans == 2 && manager.Destroyed.SequenceEqual(new[] { b.Hwnd }),
        "On-time lifecycle scan handles a missed destroy event");
});
foreach (bool mouse in new[] { true, false })
{
    Scenario((ui, manager, tracker) =>
    {
        NativeMethods.Windows[b.Hwnd] = Max(b);
        tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
        int reads = NativeMethods.ForegroundReads;
        NativeMethods.LeftDown = mouse;
        NativeMethods.Moving = !mouse;
        Timer.FireAll();
        Check(Timer.LastInterval == 1000 && NativeMethods.ForegroundReads == reads,
            "A visible tracked window needs no foreground probe or fast polling during input");

        // No destroy event. A passive scan should find the missing HWND without touching the Shell.
        NativeMethods.Windows.Remove(b.Hwnd);
        TestEnvironment.TickCount64 = Timer.NextTick;
        Timer.FireAll();
        Check(manager.Destroyed.Count == 0 && Timer.LastInterval == 500,
            "A missed destroy during input waits for a slower bounded retry");
        NativeMethods.LeftDown = NativeMethods.Moving = false;
        TestEnvironment.TickCount64 = Timer.NextTick;
        Timer.FireAll();
        Check(manager.Destroyed.SequenceEqual(new[] { b.Hwnd }),
            "The first unblocked retry handles the missed destroy");
    });
    Scenario((ui, manager, tracker) =>
    {
        tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
        NativeMethods.Windows[b.Hwnd] = Max(b) with { Eligible = false, Reason = "hidden" };
        NativeMethods.LeftDown = mouse;
        NativeMethods.Moving = !mouse;
        // No hide event. Hold input longer than the debounce period.
        for (int i = 0; i < 3; i++)
        {
            TestEnvironment.TickCount64 = Timer.NextTick;
            Timer.FireAll();
            Check(Timer.LastInterval == 500 && manager.HiddenChecks == 0 && manager.CleanupScans == 0,
                "A missed hide retries without desktop queries or cleanup while input is active");
        }
        NativeMethods.LeftDown = NativeMethods.Moving = false;
        TestEnvironment.TickCount64 = Timer.NextTick;
        Timer.FireAll();
        Check(manager.HiddenChecks == 1 && manager.Hidden.Count == 0,
            "Only the first unblocked sample starts the hide debounce");
        TestEnvironment.TickCount64 = Timer.NextTick;
        Timer.FireAll();
        Check(manager.Hidden.SequenceEqual(new[] { b.Hwnd }),
            "A persistent missed hide completes without another WinEvent");
    });
}
Scenario((ui, manager, tracker) =>
{
    tracker.Entries[a.Hwnd] = new TrackingEntry(a, Guid.NewGuid());
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.LeftDown = NativeMethods.Moving = true;
    Timer.FireAll(); // b disappeared without a destroy event.
    long retry = Timer.NextTick;
    TestEnvironment.TickCount64 = retry - 50;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_MOVESIZESTART, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Normal(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    Check(Timer.NextTick == retry, "A late drag cannot postpone a missed destroy retry");
    NativeMethods.LeftDown = false;
    TestEnvironment.TickCount64 = Timer.NextTick;
    Timer.FireAll();
    Check(manager.Restored.Count == 0 && manager.Destroyed.Count == 0 && Timer.LastInterval == 100,
        "Mouse release alone cannot restore or clean up during a move loop");
    NativeMethods.Moving = false;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_MOVESIZEEND, a.Hwnd);
    ui.Drain();
    TestEnvironment.TickCount64 = Timer.NextTick;
    Timer.FireAll();
    Check(manager.Restored.SequenceEqual(new[] { a.Hwnd }) && manager.Destroyed.SequenceEqual(new[] { b.Hwnd }),
        "The first tick after drag end restores the window and recovers the missed destroy");
});
Scenario((ui, manager, tracker) =>
{
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Windows[b.Hwnd] = Max(b) with { Eligible = false, Reason = "hidden" };
    NativeMethods.LeftDown = true;
    Timer.FireAll();
    Check(Timer.LastInterval == 500 && manager.Hidden.Count == 0,
        "An input-blocked passive scan defers a newly hidden window");
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain();
    TestEnvironment.TickCount64 = Timer.NextTick;
    Timer.FireAll();
    Check(Timer.LastInterval == 100 && manager.Restored.Count == 0,
        "A queued restore preempts the slower retry and still waits for input to end");
    NativeMethods.LeftDown = false;
    TestEnvironment.TickCount64 = Timer.NextTick;
    Timer.FireAll();
    Check(manager.Restored.SequenceEqual(new[] { b.Hwnd }), "Restore runs at the fast cadence after release");
});
Scenario((ui, manager, tracker) =>
{
    var entry = tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Windows[b.Hwnd] = Max(b) with { Eligible = false, Reason = "hidden" };
    manager.PendingHiddenCleanup = entry;
    NativeMethods.Moving = true;
    Timer.FireAll();
    Check(Timer.LastInterval == 100 && manager.CleanupScans == 0,
        "Blocked pending cleanup keeps the fast retry without touching the Shell");
    NativeMethods.Moving = false;
    TestEnvironment.TickCount64 = Timer.NextTick;
    Timer.FireAll();
    Check(manager.Hidden.SequenceEqual(new[] { b.Hwnd }), "Pending cleanup resumes after the move");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_DESTROY, b.Hwnd);
    Check(ui.Pending == 0, "Unrelated destruction needs no UI work");
    QueueNativeClick(ui, manager, b, false);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_DESTROY, b.Hwnd);
    ui.Drain();
    Check(!manager.NormalClicks.HasIntent(b.Hwnd),
        "Destroy clears a native click still waiting in the UI queue");
    int snapshots = NativeMethods.Snapshots;
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_MOVESIZEEND, b.Hwnd);
    ui.Drain();
    Check(NativeMethods.Snapshots == snapshots, "Move/size end needs no eligibility snapshot");
});
Scenario((ui, manager, tracker) =>
{
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    TestEnvironment.TickCount64 += 1;
    QueueNativeClick(ui, manager, b, true);
    TestEnvironment.TickCount64 += 1;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    ui.Drain(); Timer.FireAll();
    Check(!manager.NormalClicks.HasIntent(b.Hwnd),
        "A coalesced tracked burst retains the latest event time for native intents");
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_HIDE, b.Hwnd);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Check(ui.Pending == 3, "Coalescing never crosses a visibility transition");
});
Scenario((ui, manager, tracker) =>
{
    Timer.FireAll();
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
    manager.IsBusy = true;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    TestEnvironment.TickCount64 += 100;
    Timer.FireAll(); // COM pumped a timer tick before the posted callback.
    ui.Drain();
    Check(manager.Restored.Count == 0 && Timer.LastInterval == 100,
        "UI delivery during a busy operation retains the active timer");
    manager.IsBusy = false;
    TestEnvironment.TickCount64 += 100;
    Timer.FireAll();
    Check(manager.Restored.SequenceEqual(new[] { b.Hwnd }),
        "Deferred restore runs on the next idle tick");
});
Scenario((ui, manager, tracker) =>
{
    Timer.FireAll();
    int before = NativeMethods.Snapshots;
    for (int i = 0; i < 100; ++i)
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(NativeMethods.Snapshots == before + 100 && ui.Pending == 0 && Timer.LastInterval == 1000,
        "Repeated eligible normal samples do not wake the UI or lose transition checks");
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Normal(a);
    for (int i = 0; i < 100; ++i)
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(ui.Pending == 2, "A queued maximize must still be followed by the first normal state");
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "The queued restore canceled the preceding maximize");
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Ready(ui, a);
    Check(manager.Maximized.SequenceEqual(new[] { a.Hwnd }), "A fresh transition is accepted after coalescing");
});
Scenario((ui, manager, tracker) =>
{
    Timer.FireAll();
    int idle = Timer.LastInterval, snapshots = NativeMethods.Snapshots, shiftReads = NativeMethods.ShiftReads;
    for (int i = 0; i < 100; ++i)
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(ui.Pending == 0 && Timer.LastInterval == idle && NativeMethods.Snapshots == snapshots + 100,
        "Identical maximized samples still verify eligibility without posting or waking the timer");

    NativeMethods.Windows[a.Hwnd] = Normal(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Max(a);
    for (int i = 0; i < 100; ++i)
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(ui.Pending == 2 && NativeMethods.ShiftReads == shiftReads + 1,
        "A queued restore and maximize retain both edges with one Shift query");
    NativeMethods.ShiftDown = true;
    ui.Drain();
    TestEnvironment.TickCount64 += 199;
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(ui.Pending == 0, "Later duplicates leave the original pending transition alone");
    Timer.FireAll();
    Check(manager.Maximized.Count == 0, "The first maximize still observes its debounce");
    TestEnvironment.TickCount64++;
    Timer.FireAll();
    Check(manager.Maximized.SequenceEqual(new[] { a.Hwnd }),
        "The first maximize keeps its callback-time modifier and original deadline");
}, initialMaximized: true);
Scenario((ui, manager, tracker) =>
{
    QueueNativeClick(ui, manager, a, false);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Normal(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    Check(!manager.NormalClicks.MayHaveIntent(a.Hwnd),
        "A queued native click observes even an unchanged maximize and clears on restore");

    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Max(a) with { Eligible = false, Reason = "hidden" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(ui.Pending == 3, "A change in eligibility separates otherwise identical maximized samples");
    Ready(ui, a);
    Check(manager.Maximized.Count == 0, "Regaining eligibility while maximized only reseeds the baseline");
}, initialMaximized: true);
Scenario((ui, manager, tracker) =>
{
    QueueNativeClick(ui, manager, a, true);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    ui.Drain();
    Check(!manager.NormalClicks.MayHaveIntent(a.Hwnd),
        "A normal observation clears an earlier native restore that is still queued");
    NativeMethods.Foreground = b.Hwnd;
    NativeMethods.Windows[b.Hwnd] = Normal(b);
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_FOREGROUND, b.Hwnd);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_DESTROY, b.Hwnd);
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
    Ready(ui, b);
    Check(manager.Maximized.Count == 0, "Destroy invalidates a queued baseline before HWND reuse");
});
foreach (var start in new[] { NativeMethods.EVENT_SYSTEM_MOVESIZESTART, NativeMethods.EVENT_OBJECT_LOCATIONCHANGE })
{
    Scenario((ui, manager, tracker) =>
    {
        manager.PendingMaximize = tracker.Entries[b.Hwnd] = new TrackingEntry(b, Guid.NewGuid());
        NativeMethods.Windows[b.Hwnd] = start == NativeMethods.EVENT_SYSTEM_MOVESIZESTART ? Normal(b) : Max(b);
        NativeMethods.Fire(start, b.Hwnd);
        NativeMethods.Windows[b.Hwnd] = Normal(b);
        NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, b.Hwnd);
        Check(manager.PendingMaximize == null, "Drag or a completed maximize supersedes the pending command");
        ui.Drain(); Timer.FireAll();
        Check(manager.Restored.SequenceEqual(new[] { b.Hwnd }),
            "A final normal placement after manual input reaches the restore path");
    });
}
Console.WriteLine($"PASS: {assertions} admission assertions (fake platform; no Windows/COM integration).");
