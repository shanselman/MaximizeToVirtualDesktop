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
    NativeMethods.Reset();
    NativeMethods.Windows[a.Hwnd] = initialMaximized ? Max(a) : Normal(a);
    NativeMethods.Foreground = a.Hwnd;
    var ui = new Control();
    var manager = new FullScreenManager();
    var tracker = new FullScreenTracker();
    using var monitor = new WindowMonitor(manager, tracker, ui, new AppSettings());
    monitor.Start();
    body(ui, manager, tracker);
}
void Ready(Control ui, WindowIdentity window)
{
    NativeMethods.Fire(NativeMethods.EVENT_SYSTEM_MOVESIZEEND, window.Hwnd);
    ui.Drain();
    System.Windows.Forms.Timer.FireAll();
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
    ui.Drain(); System.Windows.Forms.Timer.FireAll();
    Check(manager.Restored.Contains(b.Hwnd), "Tracked background restore is not blocked by admission filter");
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_DESTROY, b.Hwnd);
    ui.Drain(); System.Windows.Forms.Timer.FireAll();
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
    manager.PendingHiddenCleanup = entry;
    NativeMethods.LeftDown = true;
    NativeMethods.Windows[b.Hwnd] = Max(b);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_SHOW, b.Hwnd);
    NativeMethods.Windows[b.Hwnd] = Max(b) with { Eligible = false, Reason = "hidden" };
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_HIDE, b.Hwnd);
    Check(manager.PendingHiddenCleanup is null, "SHOW/HIDE cancels the old retry before posted work runs");
    ui.Drain();
    Timer.FireAll(); // Reconcile is blocked by the pressed mouse button.
    NativeMethods.LeftDown = false;
    manager.CleanupStaleEntries(); // Tray timer before the next monitor tick.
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
    System.Windows.Forms.Timer.FireAll();
    Check(System.Windows.Forms.Timer.LastInterval == 1000, "Idle monitor backs off to the lifecycle cadence");
    NativeMethods.Windows[a.Hwnd] = Max(a);
    NativeMethods.Fire(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, a.Hwnd);
    Check(System.Windows.Forms.Timer.LastInterval == 100, "New work restores the fast cadence");
    ui.Drain(); System.Windows.Forms.Timer.FireAll();
    Check(System.Windows.Forms.Timer.LastInterval == 100 && manager.Maximized.Count == 0,
        "A not-yet-due admission keeps the fast cadence");
    Ready(ui, a);
    Check(manager.Maximized.Count == 1 && System.Windows.Forms.Timer.LastInterval == 1000,
        "Completed work returns to the idle cadence");
});
Console.WriteLine($"PASS: {assertions} admission assertions (fake platform; no Windows/COM integration).");
