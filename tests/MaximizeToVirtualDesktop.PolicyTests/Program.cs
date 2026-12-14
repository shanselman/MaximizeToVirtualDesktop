using MaximizeToVirtualDesktop;

int assertions = 0;
void Check(bool condition, string name)
{
    assertions++;
    if (!condition) throw new InvalidOperationException(name);
}
var window = new WindowIdentity((IntPtr)100, 200, 300);
var intent = new NormalMaximizeIntent();
Check(!intent.Observe(window, true, 10), "No intent does not suppress");
intent.Remember(window, 100, false);
Check(!intent.Observe(window, false, 101), "A pre-maximize event does not consume intent");
Check(intent.Observe(window, true, 110), "Delayed native maximize is suppressed");
Check(intent.Observe(window, true, 10000), "Suppression survives the whole maximize cycle");
Check(!intent.Observe(window, false, 10001), "Restore clears the latched cycle");
Check(!intent.Observe(window, true, 10002), "Next maximize is not suppressed");
intent.Remember(window, 20000, false);
Check(intent.Observe(window, true, 19999), "An older event cannot override newer intent");
Check(intent.Observe(window, true, 20001), "New intent survives the stale event");
intent.Forget(window.Hwnd);
Check(!intent.Observe(window, true, 20002), "Explicit virtual toggle clears native intent");
intent.Remember(window, 30000, false);
Check(!intent.Observe(window, true, 32001), "Abandoned pending intent expires");
intent.Remember(window, uint.MaxValue - 10, false);
Check(intent.Observe(window, true, 5), "Tick-count wrap is supported");
intent.Forget(window.Hwnd);
intent.Remember(window, 100, true);
Check(intent.Observe(window, true, 101), "A native restore click suppresses intermediate maximize events");
Check(!intent.Observe(window, false, 102), "Native restore clears intent");
intent.Remember(window, 100, false);
var reused = window with { ProcessId = 201 };
Check(!intent.Observe(reused, true, 101), "Different process does not inherit HWND intent");
intent.Remember(window, 100, false);
Check(!intent.Observe(window with { ThreadId = 301 }, true, 101), "Different thread does not inherit intent");
intent.BeginPost();
intent.BeginPost();
intent.EndPost();
Check(intent.MayHaveIntent(window.Hwnd), "An outstanding native click preserves event ordering");
intent.EndPost();
Check(!intent.MayHaveIntent(window.Hwnd), "The final pending post clears the fast-path guard");
var alternate = window with { Hwnd = 101 };
intent.Remember(window, 100, false);
intent.Remember(alternate, 200, false);
intent.Remember(window with { Hwnd = 102 }, 3000, false);
Check(!intent.HasIntent(window.Hwnd) && !intent.HasIntent(alternate.Hwnd),
    "One pass prunes multiple abandoned clicks");

var hidden = new HiddenWindowPolicy();
var desktop = Guid.NewGuid();
Check(!hidden.Observe(window, desktop, true, 0), "First hide observation is not enough");
Check(!hidden.Observe(window, desktop, true, 749), "Debounce boundary before deadline");
Check(hidden.Observe(window, desktop, true, 750), "Stable hide reaches deadline");
Check(!hidden.Observe(window, desktop, false, 800), "Visible/unknown state cancels hide");
Check(!hidden.Observe(window, desktop, true, 900), "New hide restarts debounce");
hidden.Forget(window);
Check(!hidden.Observe(window, desktop, true, 1700), "SHOW event cancels between polls");
Check(!hidden.Observe(window, Guid.NewGuid(), true, 2500), "Retracking resets debounce");
hidden.RetainOnly(Array.Empty<WindowIdentity>());
Check(!hidden.Observe(window, desktop, true, 5000), "Untracking prunes debounce state");
hidden.Observe(alternate, desktop, true, 5000);
hidden.RetainOnly(new[] { alternate });
Check(hidden.Observe(alternate, desktop, true, 5900) && !hidden.Observe(window, desktop, true, 5900),
    "Pruning preserves the surviving window's elapsed hidden time");
Check(DesktopCleanupPolicy.IsHiddenCandidate(true, false, true, 0, true, false),
    "Confirmed hidden, uncloaked window is a candidate");
for (int bits = 0; bits < 64; bits++)
{
    bool exists = (bits & 1) != 0, visible = (bits & 2) != 0;
    bool known = (bits & 4) != 0, cloaked = (bits & 8) != 0;
    bool confirmed = (bits & 16) != 0, moving = (bits & 32) != 0;
    bool result = DesktopCleanupPolicy.IsHiddenCandidate(exists, visible,
        known, cloaked ? 2u : 0u, confirmed, moving);
    Check(result == (exists && !visible && known && !cloaked && confirmed && !moving),
        $"Hidden candidate truth table {bits}");
}
foreach (uint flags in new uint[] { 1, 2, 3, 4, 7, uint.MaxValue })
    Check(!DesktopCleanupPolicy.IsHiddenCandidate(true, false, true, flags, true, false),
        $"Cloak flags {flags} do not imply a close");
var original = Guid.NewGuid();
var current = Guid.NewGuid();
var absent = Guid.NewGuid();
Guid[] ids = { original, desktop, current };
Check(DesktopCleanupPolicy.SelectFallback(ids, desktop, original, current) == original,
    "Prefer original desktop");
Check(DesktopCleanupPolicy.SelectFallback(ids, desktop, absent, current) == current,
    "Missing original falls back to current");
Check(DesktopCleanupPolicy.SelectFallback(ids, desktop, absent, desktop) == original,
    "Deleting current chooses left adjacent");
Check(DesktopCleanupPolicy.SelectFallback(ids, original, absent, original) == desktop,
    "First desktop chooses right adjacent");
Check(DesktopCleanupPolicy.SelectFallback(new[] { desktop }, desktop, absent, desktop) == null,
    "Never delete the last desktop");
Console.WriteLine($"PASS: {assertions} policy assertions (no Win32 or COM calls).");
