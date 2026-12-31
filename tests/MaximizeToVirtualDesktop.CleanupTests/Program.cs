using System.Text.Json;
using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;
using FormsTimer = System.Windows.Forms.Timer;

int assertions = 0;
void Check(bool value, string message)
{
    assertions++;
    if (!value) throw new InvalidOperationException(message);
}

var defaults = new AppSettings();
Check(defaults.AnimateDesktopSwitches && !defaults.AnimateWindowMaximization,
    "New settings enable only the desktop slide");
var legacy = JsonSerializer.Deserialize<AppSettings>("""{"AnimateDesktopSwitches":false}""")!;
Check(!legacy.AnimateDesktopSwitches && !legacy.AnimateWindowMaximization,
    "Older settings preserve disabled slides and default to instant maximization");
foreach (var (slide, zoom) in new[] { (false, false), (false, true), (true, false), (true, true) })
{
    var settings = new AppSettings { AnimateDesktopSwitches = slide, AnimateWindowMaximization = zoom };
    var roundTrip = JsonSerializer.Deserialize<AppSettings>(JsonSerializer.Serialize(settings))!;
    Check(roundTrip.AnimateDesktopSwitches == slide && roundTrip.AnimateWindowMaximization == zoom,
        $"Animation settings round-trip independently (slide={slide}, zoom={zoom})");
}

var f = new Fixture();
f.Vds.RemoveSucceeds = false;
NativeMethods.Windows.Remove(f.Hwnd);
f.Manager.HandleWindowDestroyed(f.Hwnd);
Check(f.Tracker.Count == 1 && TrackerPersistence.Saved.Count == 1, "Failure keeps ownership and persistence");
f.Manager.CleanupStaleEntries();
Check(f.Vds.RemoveCalls == 1, "Failure is backed off, not retried in a tight loop");
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && TrackerPersistence.Saved.Count == 0, "Successful retry commits cleanup");
Check(f.Vds.RemoveCalls == 2, "Successful retry is attempted exactly once");

f = new Fixture();
f.Window.Visible = false;
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Tracker.Count == 0 && NativeMethods.IsWindow(f.Hwnd), "Hidden window remains alive after cleanup");
Check(!f.Window.Visible && NativeMethods.ShowCalls == 0 && NativeMethods.PlacementWrites == 0,
    "Hidden cleanup never shows or repositions the window");
Check(f.Vds.MoveCalls == 0 && f.Window.Desktop == f.Original, "Hidden cleanup uses the deletion fallback, not MoveView");

f = new Fixture();
f.Window.Visible = false; f.Window.Minimized = true;
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 1, "Minimize-to-tray (hidden + iconic) is cleaned up");
Check(NativeMethods.ShowCalls == 0 && NativeMethods.PlacementWrites == 0,
    "Minimize-to-tray cleanup never shows or repositions the window");

f = new Fixture();
f.Window.Minimized = true;
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Tracker.Count == 1 && f.Vds.RemoveCalls == 0, "Ordinary (visible) minimize is not a close");

f = new Fixture();
f.Window.Visible = false; f.Vds.RemoveSucceeds = false;
f.Manager.HandleWindowHidden(f.Hwnd);
f.Window.Visible = true; f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 1 && f.Vds.RemoveCalls == 1, "Showing the window cancels pending hide cleanup");

f = new Fixture();
f.Window.Minimized = true;
f.Manager.Restore(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Window.Minimized, "Minimized state is preserved");
Check(NativeMethods.ShowCalls == 0 && NativeMethods.PlacementWrites == 0, "Minimize does not normalize placement");

f = new Fixture();
f.Window.Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL };
f.Manager.Restore(f.Hwnd);
Check(NativeMethods.PlacementWrites == 0, "Drag-to-restore retains its current placement");

f = new Fixture();
f.Window.Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL };
f.Vds.RemoveSucceeds = false;
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
Check(f.Vds.RemoveCalls == 1 && f.Tracker.Count == 1, "Failed automatic restore keeps ownership");
f.Window.Placement = new() { showCmd = NativeMethods.SW_MAXIMIZE };
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 1 && f.Vds.RemoveCalls == 1 && NativeMethods.PlacementWrites == 0,
    "Re-maximize cancels a failed automatic restore without touching placement");
f.Window.Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL };
f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 1, "The canceled automatic restore cannot revive on a later scan");
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 2, "A fresh restore observation can still clean up");

f = new Fixture();
f.Window.Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL };
f.Vds.RemoveSucceeds = false;
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
f.Window.Visible = false;
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 1 && f.Vds.RemoveCalls == 1, "A newly hidden window waits for the hide debounce");

f = new Fixture();
f.Vds.RemoveSucceeds = false;
f.Manager.Toggle(f.Hwnd);
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 2 && NativeMethods.PlacementWrites == 1,
    "An explicit toggle still retries while the tracked window is maximized");

f = new Fixture();
f.Vds.RemoveSucceeds = false;
f.Manager.Restore(f.Hwnd);
f.Window.Visible = false;
f.Manager.HandleWindowHidden(f.Hwnd);
f.Window.Visible = true;
f.Manager.CancelHiddenCleanup(f.Tracker.Get(f.Hwnd)!);
f.Vds.RemoveSucceeds = true;
f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && NativeMethods.PlacementWrites == 1 && f.Vds.SwitchCalls == 1,
    "Hide/show cannot drop an explicit restore or replay the return slide");

foreach (bool animate in new[] { true, false })
{
    f = new Fixture();
    f.Settings.AnimateDesktopSwitches = animate;
    f.Manager.Restore(f.Hwnd);
    Check(f.Vds.LastSwitchAnimated == animate && f.Vds.Current == f.Original && f.Tracker.Count == 0,
        $"An active restore respects AnimateDesktopSwitches={animate}");
}

f = new Fixture();
f.Window.Placement.showCmd = NativeMethods.SW_SHOWNORMAL;
f.Vds.DuringSwitch = () => f.Window.Cloak = 2;
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
Check(f.Vds.LastSwitchAnimated == true && f.Tracker.Count == 0,
    "The return slide itself can cloak the restored window");

f = new Fixture();
f.Vds.DuringLookup = () => f.Vds.Current = f.Other;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.SwitchCalls == 0 && f.Vds.Current == f.Other && NativeMethods.ForegroundWrites == 0,
    "A user desktop switch during lookup wins over the return animation");

f = new Fixture();
f.Vds.SwitchSucceeds = false;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.RemoveCalls == 0 && f.Manager.HasPendingCleanup, "Failed return switch retains ownership");
f.Vds.SwitchSucceeds = true;
f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Vds.Current == f.Original && f.Tracker.Count == 0, "A failed return switch retries");

f = new Fixture();
f.Vds.Current = f.Other;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.Current == f.Other && NativeMethods.ForegroundWrites == 0 && f.Vds.SwitchCalls == 0,
    "Background cleanup does not steal focus");

f = new Fixture();
f.Manager.HandleWindowDestroyed(f.Hwnd);
Check(f.Vds.RemoveCalls == 0 && f.Tracker.Count == 1, "An alive HWND is not blindly treated as destroyed");
NativeMethods.Windows.Remove(f.Hwnd); f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0, "A subsequent actual destruction completes cleanup");

f = new Fixture();
f.Window.Moving = true;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.RemoveCalls == 0, "Move/size loop defers cleanup");
f.Window.Moving = false; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0, "Deferred restore retries after input loop ends");

f = new Fixture();
f.Window.Visible = false; f.Window.Cloak = 2;
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Vds.RemoveCalls == 0, "Shell cloak is not a hidden-close signal");
f.Window.Cloak = 0; f.Window.CloakKnown = false;
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Vds.RemoveCalls == 0, "Unknown cloak state is not permission to delete");
Check(f.Vds.DesktopReads == 0, "Cloaked and unknown windows require no Shell lookup");

f = new Fixture();
f.Window.Visible = false;
f.Vds.Current = f.Other;
f.Window.Desktop = f.Original;
var hiddenEntry = f.Tracker.Get(f.Hwnd)!;
Guid? currentDuringScan = null;
Check(!f.Manager.IsHiddenCandidate(hiddenEntry, ref currentDuringScan) && f.Vds.DesktopReads == 2,
    "The first missing membership uses a fresh active desktop lookup");
Check(!f.Manager.IsHiddenCandidate(hiddenEntry, ref currentDuringScan) && f.Vds.DesktopReads == 3,
    "A known different active desktop rules out the fallback without another lookup");
f.Vds.Current = f.Temp;
currentDuringScan = null;
Check(f.Manager.IsHiddenCandidate(hiddenEntry, ref currentDuringScan),
    "A new scan can confirm the active temporary desktop");
f.Vds.Current = f.Other;
Check(!f.Manager.IsHiddenCandidate(hiddenEntry, ref currentDuringScan),
    "A previous positive fallback is never reused to allow cleanup");
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Tracker.Count == 1 && f.Vds.RemoveCalls == 0, "Actual cleanup rechecks the desktop independently");

f = new Fixture();
f.Vds.RemoveSucceeds = false;
f.Manager.Restore(f.Hwnd);
var oldEntry = f.Tracker.Get(f.Hwnd)!;
f.Tracker.TryUntrack(oldEntry);
var newDesktop = Guid.NewGuid(); f.Vds.Desktops.Add(newDesktop); f.Window.Desktop = newDesktop;
f.Track(newDesktop); f.Now += 1001; f.Vds.RemoveSucceeds = true;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Get(f.Hwnd)!.TempDesktopId == newDesktop && f.Vds.RemoveCalls == 1,
    "A stale retry cannot consume a newer tracking entry");
Check(!f.Tracker.TryUntrack(oldEntry), "Conditional untracking checks reference identity");

f = new Fixture();
f.Window.ProcessId++;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && NativeMethods.PlacementWrites == 0, "Reused HWND is not repositioned");

f = new Fixture();
f.Vds.Desktops.Remove(f.Temp);
f.Manager.Restore(f.Hwnd);
Check(f.Tracker.Count == 0, "Confirmed already-absent desktop completes cleanup");

f = new Fixture();
int reentrantCalls = 0;
f.Vds.DuringRemove = () => { reentrantCalls++; f.Manager.Restore(f.Hwnd); };
f.Manager.Restore(f.Hwnd);
Check(reentrantCalls == 1 && f.Vds.RemoveCalls == 1, "Reentrant cleanup cannot double-remove a desktop");
f = new Fixture();
f.Window.Visible = false; f.Vds.RemoveSucceeds = false;
f.Manager.HandleWindowHidden(f.Hwnd);
f.Manager.CancelHiddenCleanup(f.Tracker.Get(f.Hwnd)!); // SHOW/HIDE arrived between scans.
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Vds.RemoveCalls == 1 && f.Tracker.Count == 1,
    "A show/hide pair invalidates the old retry even if the window is hidden again");

f = new Fixture();
f.Window.Visible = false;
f.Vds.DuringLookup = () => f.Manager.CancelHiddenCleanup(f.Tracker.Get(f.Hwnd)!);
f.Manager.HandleWindowHidden(f.Hwnd);
Check(f.Vds.RemoveCalls == 0 && f.Tracker.Count == 1 && !f.Manager.HasPendingCleanup,
    "A visibility event pumped while resolving desktop IDs cancels removal");

f = new Fixture();
f.Window.Placement.showCmd = NativeMethods.SW_SHOWNORMAL;
f.Vds.DuringLookup = () => f.Window.Placement.showCmd = NativeMethods.SW_MAXIMIZE;
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
Check(f.Vds.RemoveCalls == 0 && !f.Manager.HasPendingCleanup,
    "Re-maximizing during Shell lookup also cancels observed restore");

foreach (bool show in new[] { true, false })
{
    f = new Fixture();
    f.Window.Visible = false;
    f.Vds.DuringLookup = () =>
    {
        if (show) f.Window.Visible = true;
        else f.Window.Cloak = 2;
    };
    f.Manager.HandleWindowHidden(f.Hwnd);
    Check(f.Vds.RemoveCalls == 0 && !f.Manager.HasPendingCleanup,
        "A show or cloak change during lookup cancels cleanup before WinEvent delivery");
}
f = new Fixture();
f.Vds.DuringLookup = () => f.Window.Moving = true;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.RemoveCalls == 0 && f.Manager.HasPendingCleanup, "Input during lookup defers deletion");
f.Window.Moving = false;
f.Vds.DuringLookup = null;
f.Now += 1000;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Vds.RemoveCalls == 1 && f.Tracker.Count == 0, "A deferred deletion can resume on a later scan");

f = new Fixture();
f.Window.Placement.showCmd = NativeMethods.SW_SHOWNORMAL;
f.Vds.DuringRemove = () => f.Window.Placement.showCmd = NativeMethods.SW_MAXIMIZE;
f.Manager.RestoreObserved(f.Tracker.Get(f.Hwnd)!);
Check(f.Tracker.Count == 0 && NativeMethods.PlacementWrites == 0,
    "A maximize during removal is not overwritten by the completed automatic restore");

f = new Fixture();
NativeMethods.Foreground = 2000;
var otherWindow = NativeMethods.Windows[2000] = new() { ThreadId = 201, Moving = true };
f.Manager.Restore(f.Hwnd);
Check(f.Vds.RemoveCalls == 0, "A drag on a different foreground thread blocks cleanup");
otherWindow.Moving = false;
f.Window.Moving = true;
f.Now += 1000;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Vds.RemoveCalls == 0, "The tracked window's own thread can still block cleanup");
f.Window.Moving = false;
f.Now += 1000;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Vds.RemoveCalls == 1, "Cleanup resumes when both input threads are idle");

f = new Fixture();
f.Vds.RemoveSucceeds = false;
f.Vds.DuringRemove = () => f.Now += 1100;
NativeMethods.Windows.Remove(f.Hwnd);
f.Manager.CleanupStaleEntries();
Check(f.Vds.RemoveCalls == 1, "A slow failure is attempted only once within the same scan");
f.Now += 999;
f.Manager.CleanupStaleEntries();
Check(f.Vds.RemoveCalls == 1, "Retry delay starts when the slow failure finishes");
f.Now++;
f.Manager.CleanupStaleEntries();
Check(f.Vds.RemoveCalls == 2, "Retry resumes at the new deadline");

f = new Fixture();
f.TrackAnother(2000);
f.TrackAnother(3000);
TrackerPersistence.Saves = 0;
f.Manager.RestoreAll();
Check(f.Tracker.Count == 0 && TrackerPersistence.Saves == 1 && TrackerPersistence.Saved.Count == 0,
    "Restore All commits one empty snapshot after success");
Check(FakeMarshal.Releases == 3 && f.Vds.RemoveCalls == 3,
    "Batching still removes and releases every desktop exactly once");

f = new Fixture();
f.TrackAnother(2000);
f.TrackAnother(3000);
TrackerPersistence.Saves = 0;
f.Vds.DuringRemove = () => f.Vds.RemoveSucceeds = f.Vds.RemoveCalls != 2;
f.Manager.RestoreAll();
Check(f.Tracker.Count == 1 && TrackerPersistence.Saves == 1
    && TrackerPersistence.Saved.Single().TempDesktopId == f.Tracker.GetAll().Single().TempDesktopId,
    "Partial success persists just the failed desktop");
f.Now += 1000;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && TrackerPersistence.Saves == 2, "The failed member retries normally");

f = new Fixture();
TrackerPersistence.Saves = 0;
f.Vds.RemoveSucceeds = false;
f.Manager.RestoreAll();
Check(TrackerPersistence.Saves == 0 && TrackerPersistence.Saved.Single().TempDesktopId == f.Temp,
    "An unchanged batch does not rewrite the recovery file");

f = new Fixture();
try
{
    f.Tracker.BatchRemovals(() =>
    {
        f.Tracker.TryUntrack(f.Tracker.Get(f.Hwnd)!);
        f.TrackAnother(2000);
        Check(TrackerPersistence.Saved.Single().TempDesktopId == f.Tracker.Get(2000)!.TempDesktopId,
            "New ownership is saved immediately even in a removal batch");
        f.Tracker.TryUntrack(f.Tracker.Get(2000)!);
        throw new InvalidOperationException("simulated interruption");
    });
}
catch (InvalidOperationException ex) when (ex.Message == "simulated interruption") { }
Check(TrackerPersistence.Saved.Count == 0, "A batch exception still flushes the last removal");

foreach (var (scenario, change) in new (string, Action<Fixture>)[]
{
    ("window pin", x => x.Vds.WindowPinned = true),
    ("application pin", x => x.Vds.AppPinned = true),
    ("unknown pin status", x => x.Vds.WindowPinned = null),
})
{
    f = new Fixture(tracked: false);
    change(f);
    f.Manager.Toggle(f.Hwnd);
    Check(f.Vds.Desktops.Count == 2 && f.Vds.MoveCalls == 0 && f.Tracker.Count == 0
        && f.Vds.PinWrites == 0 && FormsTimer.Running.Count == 0,
        $"Do not change desktops or pins for {scenario}");
}

f = new Fixture(tracked: false);
f.Vds.WindowPinned = null;
f.Manager.PinToggle(f.Hwnd);
Check(f.Vds.PinWrites == 0, "An unknown pin state does not become a pin command");
f.Vds.WindowPinned = false;
f.Manager.PinToggle(f.Hwnd);
Check(f.Vds.WindowPinned == true, "Explicit pin still works");
f.Manager.PinToggle(f.Hwnd);
Check(f.Vds.WindowPinned == false, "Explicit unpin still works");

foreach (bool? recoveredPin in new bool?[] { false, true, null })
{
    f = new Fixture(tracked: false);
    f.Vds.WindowPinned = null;
    f.Vds.PinAfterReconnect = recoveredPin;
    f.Manager.Toggle(f.Hwnd);
    Check(f.Vds.PinReconnects == 1 && f.Vds.PinWrites == 0 && f.Vds.MoveCalls == (recoveredPin == false ? 1 : 0),
        "Retry pin service once; only a verified unpinned window can move");
}

f = new Fixture(tracked: false);
f.Window.Placement.showCmd = NativeMethods.SW_MAXIMIZE;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 1 && FormsTimer.Running.Count == 0 && NativeMethods.ShowCalls == 0,
    "A window already maximized after switching needs neither delay nor ShowWindow");

f = new Fixture(tracked: false);
f.Window.Elevated = true;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 1 && FormsTimer.Running.Count == 0 && NativeMethods.ShowCalls == 0,
    "An elevated window is tracked without a delayed maximize");

foreach (bool slide in new[] { true, false })
foreach (bool animateWindow in new[] { false, true })
{
    f = new Fixture(tracked: false);
    f.Settings.AnimateDesktopSwitches = slide;
    f.Settings.AnimateWindowMaximization = animateWindow;
    var original = new NativeMethods.RECT(100, 50, 800, 600);
    f.Window.Placement.rcNormalPosition = original;
    f.Vds.AfterMove = () => f.Window.Cloak = 2;
    f.Vds.DuringSwitch = () =>
    {
        Check((f.Window.Placement.showCmd == NativeMethods.SW_MAXIMIZE) == !animateWindow,
            $"Prepare the cloaked window only when zoom is off (slide={slide}, zoom={animateWindow})");
        f.Window.Cloak = 0;
    };
    f.Manager.Toggle(f.Hwnd);
    Check(f.Vds.LastSwitchAnimated == slide && f.Tracker.Count == 1, "The slide preference is independent");
    Check(FormsTimer.Running.Count == (slide && animateWindow ? 1 : 0), "Only two animations need spacing");
    if (slide && animateWindow) { f.Now += 250; FormsTimer.Running.Single().Fire(); }
    Check(f.Window.Placement.showCmd == NativeMethods.SW_MAXIMIZE
        && NativeMethods.ShowCalls + NativeMethods.PlacementWrites == 1 && NativeMethods.TransitionWrites == 0,
        "Maximize exactly once without touching transition attributes on the prepared or animated path");
    f.Vds.DuringSwitch = null;
    f.Manager.Toggle(f.Hwnd);
    Check(f.Window.Desktop == f.Original && f.Window.Placement.showCmd == NativeMethods.SW_SHOWNORMAL
        && f.Window.Placement.rcNormalPosition == original, "Toggle restores the original window rectangle");
}

f = new Fixture(tracked: false);
f.Vds.AfterMove = () => f.Window.Cloak = 2;
f.Vds.SwitchSucceeds = false;
f.Manager.Toggle(f.Hwnd);
Check(f.Window.Desktop == f.Original && f.Window.Placement.showCmd == NativeMethods.SW_SHOWNORMAL
    && NativeMethods.PlacementWrites == 2 && f.Tracker.Count == 0, "A failed switch undoes pre-maximization");

foreach (var (reason, change) in new (string, Action<Fixture>)[]
{
    ("app cloak", x => x.Window.Cloak = 1),
    ("inherited cloak", x => x.Window.Cloak = 4),
    ("elevated", x => x.Window.Elevated = true),
    ("hidden", x => x.Window.Visible = false),
    ("minimized", x => x.Window.Minimized = true),
    ("dragging", x => x.Window.Moving = true),
    ("changed bounds", x => x.Window.Placement.rcNormalPosition.Top++),
    ("pinned", x => x.Vds.AppPinned = true),
    ("changed desktop", x => x.Window.Desktop = x.Other),
    ("reused handle", x => x.Window.ThreadId++),
})
{
    f = new Fixture(tracked: false);
    f.Vds.AfterMove = () => { f.Window.Cloak = 2; change(f); };
    f.Manager.Toggle(f.Hwnd);
    Check(NativeMethods.PlacementWrites == 0 && NativeMethods.ShowCalls == 0,
        $"Skip pre-maximization for {reason}");
}

f = new Fixture(tracked: false);
f.Vds.AfterMove = () => f.Window.Cloak = 2;
f.Vds.DuringSwitch = () =>
{
    f.Window.Cloak = 0;
    f.Window.Placement.showCmd = NativeMethods.SW_SHOWNORMAL;
    f.Window.Placement.rcNormalPosition.Left = 75;
};
f.Manager.Toggle(f.Hwnd);
Check(NativeMethods.ShowCalls == 0 && f.Manager.HasPendingCleanup && FormsTimer.Running.Count == 0,
    "A restore during the slide supersedes the prepared maximize");
f.Vds.DuringSwitch = null;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Tracker.Count == 0 && f.Window.Placement.rcNormalPosition.Left == 75,
    "Cleanup keeps the rectangle chosen during the slide");

foreach (bool interceptedClick in new[] { false, true })
{
    f = new Fixture(tracked: false);
    NativeMethods.MouseDown = true;
    f.Vds.AfterMove = () => f.Window.Cloak = 2;
    f.Vds.DuringSwitch = () => f.Window.Cloak = 0;
    f.Manager.Toggle(f.Hwnd, fromMaximizeButton: interceptedClick);
    Check(NativeMethods.PlacementWrites == (interceptedClick ? 1 : 0) && NativeMethods.ShowCalls == 0,
        "Only an intercepted maximize click may prepare the window with the mouse held");
    if (!interceptedClick)
    {
        NativeMethods.MouseDown = false;
        FormsTimer.Running.Single().Fire();
        Check(NativeMethods.ShowCalls == 1, "A hotkey during mouse input waits for release");
    }
}

f = new Fixture(tracked: false);
f.Vds.DuringSwitch = () => f.Vds.DuringRead = () => NativeMethods.Foreground = 2222;
f.Manager.Toggle(f.Hwnd);
Check(NativeMethods.ForegroundWrites == 0 && NativeMethods.ShowCalls == 0 && NativeMethods.Foreground == 2222,
    "An immediate maximize must not steal focus after a Shell call");

f = new Fixture(tracked: false);
f.Vds.DuringSwitch = () => f.Vds.Current = f.Original;
f.Manager.Toggle(f.Hwnd);
Check(NativeMethods.ShowCalls == 0 && FormsTimer.Running.Count == 1,
    "The Shell can still report the original desktop immediately after switching");
f.Vds.Current = f.Window.Desktop;
FormsTimer.Running.Single().Fire();
Check(NativeMethods.ShowCalls == 1, "The first ready tick maximizes the target");

foreach (bool? disabled in new bool?[] { true, false, null })
{
    f = new Fixture(tracked: false);
    f.Window.TransitionsDisabled = disabled;
    NativeMethods.DuringShow = () => Check(f.Window.TransitionsDisabled != false,
        "Suppress the fallback transition only when the prior value is known");
    f.Manager.Toggle(f.Hwnd);
    Check(NativeMethods.ShowCalls == 1 && FormsTimer.Running.Count == 0
        && f.Window.TransitionsDisabled == disabled && NativeMethods.TransitionWrites == (disabled == false ? 2 : 0),
        "An uncloaked target is maximized immediately and its original transition policy is preserved");
}

f = new Fixture(tracked: false);
NativeMethods.DuringShow = () => f.Window.ThreadId++;
f.Manager.Toggle(f.Hwnd);
Check(NativeMethods.TransitionWrites == 1 && NativeMethods.ForegroundWrites == 0,
    "Do not reset DWM attributes on a reused handle");

f = new Fixture(tracked: false);
f.Vds.AfterMove = () => { f.Window.Cloak = 2; f.Window.PlacementRejected = true; };
f.Manager.Toggle(f.Hwnd);
var retry = FormsTimer.Running.Single();
Check(retry.Interval < 250 && NativeMethods.ShowCalls == 0 && NativeMethods.PlacementWrites == 1,
    "Rejected preparation waits for a safe foreground window without the animation delay");
f.Window.Cloak = 0;
retry.Fire();
retry.Fire();
Check(NativeMethods.ShowCalls == 1 && FormsTimer.Running.Count == 0, "The fast fallback also runs once");

f = new Fixture(tracked: false, animateMaximize: true);
f.Manager.MaximizeToDesktop(f.Hwnd);
var pending = f.Tracker.Get(f.Hwnd)!;
Check(f.Vds.LastSwitchAnimated == true, "Maximize requests the native slide by default");
var timer = FormsTimer.Running.Single();
Check(TrackerPersistence.Saved.Single().TempDesktopId == pending.TempDesktopId
    && timer.Interval == 250 && f.Manager.IsMaximizePending(pending) && !f.Manager.IsBusy && NativeMethods.ShowCalls == 0,
    "Ownership is durable and the UI is available during the switch animation");
f.Manager.RestoreObserved(pending);
Check(f.Vds.RemoveCalls == 0, "A temporary normal placement is not a restore");
f.Now += 250;
timer.Fire();
timer.Fire();
Check(NativeMethods.ShowCalls == 1 && !f.Manager.IsMaximizePending(pending) && FormsTimer.Running.Count == 0,
    "A pending maximize runs once and releases its timer");

foreach (var (scenario, interrupt) in new (string, Action<Fixture>)[]
{
    ("showing another window", x => NativeMethods.Foreground = 2222),
    ("switching away", x => x.Vds.Current = x.Other),
    ("pinning during the switch", x => x.Vds.WindowPinned = true),
    ("moving to another desktop", x => x.Window.Desktop = x.Other),
    ("title-bar drag", x => x.Window.Moving = true),
    ("moved window", x => x.Window.Placement.rcNormalPosition.Left++),
    ("already maximized", x => x.Window.Placement.showCmd = NativeMethods.SW_MAXIMIZE),
    ("minimized", x => x.Window.Minimized = true),
    ("hidden", x => x.Window.Visible = false),
    ("destroyed", x => NativeMethods.Windows.Remove(x.Hwnd)),
    ("reused handle", x => x.Window.ProcessId++),
    ("identity change in Shell call", x => x.Vds.DuringRead = () => x.Window.ThreadId++),
    ("explicit restore", x => x.Manager.Restore(x.Hwnd)),
    ("Restore All", x => x.Manager.RestoreAll()),
    ("Explorer restart", x => x.Manager.ResetAfterExplorerRestart()),
    ("expired switch", x => x.Now += 1000),
    ("slow Shell call", x => x.Vds.DuringRead = () => x.Now += 1000),
})
{
    f = new Fixture(tracked: false, animateMaximize: true);
    f.Manager.MaximizeToDesktop(f.Hwnd);
    timer = FormsTimer.Running.Single();
    interrupt(f);
    int focusBeforeTick = NativeMethods.ForegroundWrites;
    f.Now += 250;
    timer.Fire();
    Check(NativeMethods.ShowCalls == 0 && NativeMethods.ForegroundWrites == focusBeforeTick && FormsTimer.Running.Count == 0,
        $"A delayed maximize cannot override {scenario}");
}

foreach (var (scenario, interrupt) in new (string, Action<Fixture>)[]
{
    ("focus loss", x => NativeMethods.Foreground = 2222),
    ("switch away", x => x.Vds.Current = x.Other),
    ("new bounds", x => x.Window.Placement.rcNormalPosition.Left++),
    ("timer expiry", x => x.Now += 1001),
})
{
    f = new Fixture(tracked: false, animateMaximize: true);
    f.Manager.MaximizeToDesktop(f.Hwnd);
    interrupt(f);
    var current = f.Vds.Current;
    var bounds = f.Window.Placement.rcNormalPosition;
    FormsTimer.Running.Single().Fire();
    f.Now += 1001;
    f.Manager.RetryPendingCleanup(f.Now);
    Check(f.Tracker.Count == 0 && f.Window.Desktop == f.Original && f.Vds.RemoveCalls == 1,
        $"Cancellation after {scenario} cleans up without another window event");
    Check(NativeMethods.ForegroundWrites == 0 && NativeMethods.PlacementWrites == 0
        && f.Window.Placement.rcNormalPosition == bounds && (current != f.Other || f.Vds.Current == current),
        $"Cancellation after {scenario} respects new focus and placement");
}

f = new Fixture(tracked: false, animateMaximize: true);
f.Manager.MaximizeToDesktop(f.Hwnd);
NativeMethods.Foreground = 2222;
FormsTimer.Running.Single().Fire();
f.Window.Placement.showCmd = NativeMethods.SW_MAXIMIZE;
f.Now += 1001;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Tracker.Count == 1 && !f.Manager.HasPendingCleanup && f.Vds.RemoveCalls == 0,
    "A new maximize supersedes queued cancellation");

foreach (var (condition, change) in new (string, Action<Fixture, bool>)[]
{
    ("switch animation", (x, wait) => x.Window.Cloak = wait ? 2u : 0u),
    ("held button", (x, wait) => NativeMethods.MouseDown = wait),
    ("unknown active desktop", (x, wait) => x.Vds.CurrentUnavailable = wait),
    ("unknown placement", (x, wait) => x.Window.PlacementUnavailable = wait),
})
{
    f = new Fixture(tracked: false, animateMaximize: true);
    f.Manager.MaximizeToDesktop(f.Hwnd);
    timer = FormsTimer.Running.Single();
    change(f, true);
    f.Now += 250;
    timer.Fire();
    Check(NativeMethods.ShowCalls == 0 && FormsTimer.Running.Count == 1, $"Defer during {condition}");
    change(f, false);
    f.Now += 250;
    timer.Fire();
    Check(NativeMethods.ShowCalls == 1 && FormsTimer.Running.Count == 0, $"Resume after {condition}");
}

f = new Fixture(tracked: false, animateMaximize: true);
f.Vds.DuringSwitch = () => f.Window.PlacementUnavailable = true;
f.Manager.MaximizeToDesktop(f.Hwnd);
f.Window.PlacementUnavailable = false;
f.Now += 250;
FormsTimer.Running.Single().Fire();
Check(NativeMethods.ShowCalls == 1, "A transient placement failure after switch can recover");

f = new Fixture(tracked: false, animateMaximize: true);
f.Manager.MaximizeToDesktop(f.Hwnd);
f.Window.Cloak = 2;
timer = FormsTimer.Running.Single();
int reads = f.Vds.DesktopReads;
for (int tick = 0; tick < 8; tick++)
{
    f.Now += 250;
    timer.Fire();
}
Check(NativeMethods.ShowCalls == 0 && FormsTimer.Running.Count == 0 && f.Vds.DesktopReads == reads,
    "Persistent cloak expires after the bounded slide extension without querying the Shell");
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Vds.RemoveCalls == 0 && f.Manager.HasPendingCleanup, "Do not remove a desktop mid-animation");
f.Window.Cloak = 0;
f.Now += 1001;
f.Manager.RetryPendingCleanup(f.Now);
Check(f.Tracker.Count == 0, "Cleanup resumes after the animation without a location event");

f = new Fixture(tracked: false, animateMaximize: true);
f.Manager.MaximizeToDesktop(f.Hwnd);
timer = FormsTimer.Running.Single();
f.Window.Cloak = 2;
NativeMethods.Foreground = 2222;
for (int tick = 0; tick < 4; tick++) { f.Now += 250; timer.Fire(); }
f.Window.Cloak = 0;
f.Now += 250;
timer.Fire();
Check(NativeMethods.ShowCalls == 0 && FormsTimer.Running.Count == 1,
    "A slow slide can uncloak before foreground activation without stealing focus");
NativeMethods.Foreground = f.Hwnd;
f.Now += 250;
timer.Fire();
Check(NativeMethods.ShowCalls == 1 && !f.Manager.HasPendingCleanup, "Late activation completes the intended maximize");

f = new Fixture(tracked: false, animateMaximize: true);
f.Vds.DuringSwitch = () => NativeMethods.Foreground = 2222;
f.Manager.MaximizeToDesktop(f.Hwnd);
NativeMethods.Foreground = 2222;
timer = FormsTimer.Running.Single();
f.Now += 250;
timer.Fire();
NativeMethods.Foreground = f.Hwnd;
f.Now += 250;
timer.Fire();
Check(NativeMethods.ShowCalls == 1 && !f.Manager.HasPendingCleanup,
    "Activation can arrive late even when the first sample is already uncloaked");

foreach (bool moveSucceeded in new[] { false, true })
{
    f = new Fixture(tracked: false);
    f.Vds.MoveSucceeds = moveSucceeded;
    f.Vds.SwitchSucceeds = false;
    f.Vds.RemoveSucceeds = false;
    f.Manager.MaximizeToDesktop(f.Hwnd);
    Check(f.Manager.HasPendingCleanup && TrackerPersistence.Saved.Count == 1 && f.Vds.Desktops.Count == 3,
        "Failed rollback keeps the temporary desktop recoverable");
    f.Vds.RemoveSucceeds = true;
    f.Now += 1001;
    f.Manager.CleanupStaleEntries();
    Check(f.Vds.Desktops.Count == 2 && f.Tracker.Count == 0 && TrackerPersistence.Saved.Count == 0
        && NativeMethods.PlacementWrites == 0 && NativeMethods.ForegroundWrites == 0,
        "Rollback retry removes only the new desktop without touching window state");
}

f = new Fixture(tracked: false);
f.Vds.MoveSucceeds = false;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 1 && f.Vds.MoveCalls == 1 && FormsTimer.Running.Count == 0,
    "A failed move removes the empty desktop without a second move");
f = new Fixture(tracked: false);
f.Vds.SwitchSucceeds = false;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 1 && f.Vds.MoveCalls == 2
    && f.Window.Desktop == f.Original && FormsTimer.Running.Count == 0,
    "A failed switch moves the one window back and rolls the desktop back");

Console.WriteLine($"PASS: {assertions} production manager/tracker assertions with platform fakes.");

internal sealed class Fixture
{
    public readonly IntPtr Hwnd = (IntPtr)1000;
    public readonly Guid Original = Guid.NewGuid(), Temp = Guid.NewGuid(), Other = Guid.NewGuid();
    public readonly VirtualDesktopService Vds = new();
    public readonly FullScreenTracker Tracker = new();
    public readonly FullScreenManager Manager;
    public readonly AppSettings Settings = new();
    public long Now;
    public NativeMethods.Window Window => NativeMethods.Windows[Hwnd];
    public Fixture(bool tracked = true, bool animateMaximize = false)
    {
        NativeMethods.Reset(); TrackerPersistence.Delete();
        Settings.AnimateWindowMaximization = animateMaximize;
        Vds.Desktops.UnionWith(new[] { Original, Other });
        Vds.Current = tracked ? Temp : Original;
        NativeMethods.Windows[Hwnd] = new NativeMethods.Window { Desktop = Vds.Current };
        Manager = new(Vds, Tracker, Settings, () => Now);
        if (tracked)
        {
            Vds.Desktops.Add(Temp);
            Track(Temp);
        }
        else Window.Placement.showCmd = NativeMethods.SW_SHOWNORMAL;
    }
    public void Track(Guid desktop)
        => TrackWindow(Hwnd, desktop);
    public void TrackAnother(IntPtr hwnd)
    {
        var desktop = Guid.NewGuid();
        Vds.Desktops.Add(desktop);
        NativeMethods.Windows[hwnd] = new NativeMethods.Window { Desktop = desktop };
        TrackWindow(hwnd, desktop);
    }
    private void TrackWindow(IntPtr hwnd, Guid desktop)
        => Tracker.Track(new TrackingEntry(NativeMethods.ReadWindowIdentity(hwnd), Original, desktop,
            new FakeDesktop(desktop), "Probe", new() { showCmd = NativeMethods.SW_SHOWNORMAL }));
}
