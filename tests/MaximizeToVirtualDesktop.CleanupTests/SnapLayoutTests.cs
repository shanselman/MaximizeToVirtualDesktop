using System.Text.Json;
using MaximizeToVirtualDesktop.Interop;
using FormsTimer = System.Windows.Forms.Timer;

namespace MaximizeToVirtualDesktop;

internal static class SnapLayoutTests
{
    private const int Partner = 2000;

    private static Fixture Layout(SnapLayoutMode mode = SnapLayoutMode.Automatic)
    {
        var f = new Fixture(tracked: false);
        f.Settings.SnapLayoutMode = mode;
        f.Window.Bounds = new(0, 0, 400, 800);
        NativeMethods.Windows[Partner] = new()
        {
            Desktop = f.Original, Bounds = new(400, 0, 800, 400),
            Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL }
        };
        NativeMethods.Windows[3000] = new()
        {
            Desktop = f.Original, Bounds = new(400, 400, 800, 400),
            Placement = new() { showCmd = NativeMethods.SW_SHOWNORMAL }
        };
        return f;
    }

    private static void Auto(Fixture f)
        => f.Manager.MoveSnapLayout(NativeMethods.ReadWindowIdentity(f.Hwnd));

    public static void Run(Action<bool, string> check)
    {
        var defaults = JsonSerializer.Deserialize<AppSettings>("{}")!;
        check(defaults.SnapLayoutMode == SnapLayoutMode.Off, "Existing settings keep layouts disabled");
        var invalid = JsonSerializer.Deserialize<AppSettings>(
            """{"SnapLayoutMode":99,"SnapMaxWindows":0,"SnapDelayMs":99999}""")!;
        check(invalid.SnapLayoutMode == SnapLayoutMode.Off && invalid.SnapMaxWindows == 2
            && invalid.SnapDelayMs == AppSettings.MaxSnapDelayMs, "Invalid layout settings are bounded");

        foreach (var (scenario, hotkey, change) in new (string, bool, Action<Fixture>)[]
        {
            ("disabled layouts", true, x => x.Settings.SnapLayoutMode = SnapLayoutMode.Off),
            ("maximize click", false, _ => { }),
            ("incomplete layout", true, _ => NativeMethods.Windows.Remove(Partner)),
            ("too many windows", true, x => x.Settings.SnapMaxWindows = 2),
            ("excluded manual tile", true, x =>
            {
                x.Settings.IncludeManualLayouts = false;
                NativeMethods.Windows[Partner].Arranged = false;
            })
        })
        {
            var single = Layout();
            change(single);
            single.Manager.Toggle(single.Hwnd, preferLayout: hotkey);
            check(single.Tracker.GetAll().Single() is { IsSnapLayout: false } entry
                && entry.Hwnd == single.Hwnd && single.Manager.IsMaximizePending(entry)
                && single.Vds.MoveCalls == 1, $"Keep the ordinary single-window action for {scenario}");
        }

        var f = Layout(SnapLayoutMode.Off);
        Auto(f);
        f.Settings.SnapLayoutMode = SnapLayoutMode.Hotkey;
        Auto(f);
        check(f.Vds.MoveCalls == 0, "Only automatic mode accepts an observed layout");
        f.Settings.IncludeManualLayouts = false;
        f.Settings.AnimateDesktopSwitches = false;
        f.Manager.Toggle(f.Hwnd, preferLayout: true);
        var entries = f.Tracker.GetAll();
        check(entries.Count == 3 && entries.All(e => e.IsSnapLayout && e.OriginalDesktopId == f.Original
            && e.TempDesktopId == f.Vds.Current && ReferenceEquals(e.TempDesktop, entries[0].TempDesktop))
            && f.Vds.MoveCalls == 3 && f.Vds.SwitchCalls == 1 && f.Vds.LastSwitchAnimated == false,
            "The hotkey moves all arranged members to one shared desktop and switches once");
        check(TrackerPersistence.Saves == 1 && TrackerPersistence.Saved.Single().TempDesktopId == f.Vds.Current,
            "A shared desktop needs one recovery record");
        foreach (var entry in entries) f.Manager.RestoreObserved(entry);
        check(f.Vds.RemoveCalls == 0 && !f.Manager.HasPendingCleanup && FormsTimer.Running.Count == 0
            && NativeMethods.ShowCalls == 0, "Normal layout placements neither maximize nor trigger a return");
        NativeMethods.Windows[Partner].Placement.showCmd = NativeMethods.SW_MAXIMIZE;
        f.Settings.SnapLayoutMode = SnapLayoutMode.Off;
        f.Manager.Toggle(Partner, preferLayout: true);
        check(f.Tracker.Count == 0 && TrackerPersistence.Saved.Count == 0 && f.Vds.RemoveCalls == 1
            && FakeMarshal.Releases == 1 && NativeMethods.PlacementWrites == 0
            && NativeMethods.Windows.Values.All(w => w.Desktop == f.Original),
            "Any member can return the layout after disabling detection without overwriting placement");

        f = Layout();
        NativeMethods.Windows[Partner].Arranged = false;
        f.Settings.IncludeManualLayouts = false;
        Auto(f);
        check(f.Vds.MoveCalls == 0, "Automatic detection never maximizes an excluded layout");
        f.Settings.IncludeManualLayouts = true;
        Auto(f);
        check(f.Tracker.Count == 3, "Manual tiling can opt into automatic moves");
        f.Manager.Restore(Partner);
        NativeMethods.Foreground = f.Hwnd;
        Auto(f);
        check(f.Tracker.Count == 0, "Return events cannot immediately recreate a layout");
        f.Now += 2000;
        Auto(f);
        check(f.Tracker.Count == 3, "New layout events are eligible after the return settles");
        NativeMethods.Windows.Remove(Partner);
        f.Manager.HandleWindowDestroyed(Partner);
        check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 2 && FakeMarshal.Releases == 2
            && NativeMethods.Windows.Values.All(w => w.Desktop == f.Original),
            "Closing a non-anchor returns all surviving members exactly once");

        f = Layout();
        Auto(f);
        f.TrackAnother(4000);
        TrackerPersistence.Saves = 0;
        f.Manager.RestoreAll();
        check(f.Tracker.Count == 0 && f.Vds.RemoveCalls == 2 && FakeMarshal.Releases == 2
            && TrackerPersistence.Saves == 1 && TrackerPersistence.Saved.Count == 0,
            "Restore All handles a layout and an independent desktop in one batch");

        f = Layout();
        Auto(f);
        f.Vds.RemoveSucceeds = false;
        f.Manager.Restore(Partner);
        f.Manager.ResetAfterExplorerRestart();
        check(!f.Manager.HasPendingCleanup && f.Tracker.Count == 0 && TrackerPersistence.Saved.Count == 0
            && FakeMarshal.Releases == 1, "Explorer restart clears all members and one shared COM reference");

        foreach (var (scenario, change) in new (string, Action<Fixture>)[]
        {
            ("pinned partner", _ => NativeMethods.Windows[Partner].Pinned = true),
            ("pinned app", x => x.Vds.AppPinned = true),
            ("unknown pin", x => x.Vds.WindowPinned = null),
            ("unavailable desktop", x => x.Vds.CurrentUnavailable = true),
            ("different desktop", x => NativeMethods.Windows[Partner].Desktop = x.Other),
            ("desktop switch", x => x.Vds.DuringRead = () => x.Vds.Current = x.Other),
            ("reused handle", x => x.Vds.DuringRead = () => NativeMethods.Windows[Partner].ThreadId++),
            ("changed layout", x => x.Vds.DuringRead = () => x.Window.Bounds.Width--),
            ("dragging partner", _ => NativeMethods.Windows[Partner].Moving = true),
            ("held mouse", _ => NativeMethods.MouseDown = true),
        })
        {
            f = Layout();
            change(f);
            f.Manager.Toggle(f.Hwnd, preferLayout: true);
            check(f.Tracker.Count == 0 && f.Vds.MoveCalls == 0 && f.Vds.PinWrites == 0
                && TrackerPersistence.Saves == 0 && f.Vds.Desktops.Count == 2,
                $"Reject the entire layout without a single-window fallback for {scenario}");
        }

        f = Layout();
        f.Vds.DuringRead = () =>
        {
            if (f.Vds.MoveCalls == 1) NativeMethods.Windows[3000].Desktop = NativeMethods.Windows[Partner].Desktop;
        };
        Auto(f);
        check(f.Vds.MoveCalls == 2 && f.Tracker.Count == 3
            && NativeMethods.Windows.Values.All(w => w.Desktop == f.Vds.Current),
            "A window that moved along with another member does not need a duplicate move");
        f.Manager.RestoreAll();

        f = Layout();
        f.Vds.DuringRead = () => NativeMethods.MouseDown = f.Vds.MoveCalls == 3;
        Auto(f);
        check(f.Vds.SwitchCalls == 0 && f.Manager.HasPendingCleanup,
            "Input starting during the final desktop checks defers rollback without switching");
        NativeMethods.MouseDown = false;
        f.Now += 1001;
        f.Manager.RetryPendingCleanup(f.Now);
        check(f.Tracker.Count == 0 && NativeMethods.Windows.Values.All(w => w.Desktop == f.Original),
            "Deferred layout rollback completes after mouse release");

        foreach (bool partial in new[] { true, false })
        {
            f = Layout();
            if (partial) f.Vds.FailMoveAt = 2;
            else f.Vds.SwitchSucceeds = false;
            f.Vds.RemoveSucceeds = false;
            f.Manager.Toggle(f.Hwnd, preferLayout: true);
            check(f.Vds.SwitchCalls == (partial ? 0 : 1) && f.Vds.MoveCalls == (partial ? 2 : 3)
                && NativeMethods.Windows[Partner].Desktop != f.Original
                && (f.Window.Desktop == f.Original) == partial, "Move the foreground window last");
            check(f.Manager.HasPendingCleanup && f.Tracker.Count == 3 && FakeMarshal.Releases == 0
                && TrackerPersistence.Saved.Count == 1 && f.Vds.RemoveCalls == 1,
                "Failed rollback retains ownership of one desktop without a fallback maximize");
            f.Vds.RemoveSucceeds = true;
            f.Now += 1001;
            f.Manager.RetryPendingCleanup(f.Now);
            check(!f.Manager.HasPendingCleanup && f.Tracker.Count == 0 && TrackerPersistence.Saved.Count == 0
                && f.Vds.RemoveCalls == 2 && FakeMarshal.Releases == 1 && FormsTimer.Running.Count == 0
                && NativeMethods.PlacementWrites == 0 && NativeMethods.ForegroundWrites == 0
                && NativeMethods.Windows.Values.All(w => w.Desktop == f.Original),
                "Rollback retry sends moved members home after a partial move or failed switch");
        }
    }
}
