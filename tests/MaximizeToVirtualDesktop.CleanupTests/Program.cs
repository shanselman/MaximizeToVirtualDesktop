using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;

int assertions = 0;
void Check(bool value, string message)
{
    assertions++;
    if (!value) throw new InvalidOperationException(message);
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
f.Vds.RemoveSucceeds = true; f.Now += 1001;
f.Manager.CleanupStaleEntries();
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 2 && NativeMethods.PlacementWrites == 1,
    "An explicit toggle still retries while the tracked window is maximized");

f = new Fixture();
f.Vds.Current = f.Other;
f.Manager.Restore(f.Hwnd);
Check(f.Vds.Current == f.Other && NativeMethods.ForegroundWrites == 0, "Background cleanup does not steal focus");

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

f = new Fixture(tracked: false);
f.Vds.MoveSucceeds = false;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 1 && f.Vds.MoveCalls == 1,
    "A failed move removes the empty desktop without a second move");
f = new Fixture(tracked: false);
f.Vds.SwitchSucceeds = false;
f.Manager.MaximizeToDesktop(f.Hwnd);
Check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 1 && f.Vds.MoveCalls == 2
    && f.Window.Desktop == f.Original,
    "A failed switch moves the one window back and rolls the desktop back");

Console.WriteLine($"PASS: {assertions} production manager/tracker assertions with platform fakes.");

internal sealed class Fixture
{
    public readonly IntPtr Hwnd = (IntPtr)1000;
    public readonly Guid Original = Guid.NewGuid(), Temp = Guid.NewGuid(), Other = Guid.NewGuid();
    public readonly VirtualDesktopService Vds = new();
    public readonly FullScreenTracker Tracker = new();
    public readonly FullScreenManager Manager;
    public long Now;
    public NativeMethods.Window Window => NativeMethods.Windows[Hwnd];
    public Fixture(bool tracked = true)
    {
        NativeMethods.Reset(); TrackerPersistence.Delete();
        Vds.Desktops.UnionWith(new[] { Original, Other });
        Vds.Current = tracked ? Temp : Original;
        NativeMethods.Windows[Hwnd] = new NativeMethods.Window { Desktop = Vds.Current };
        Manager = new(Vds, Tracker, new AppSettings(), () => Now);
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
