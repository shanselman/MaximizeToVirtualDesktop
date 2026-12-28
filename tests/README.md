# Window lifecycle regression validation

These executable test projects target .NET 10 and add no NuGet dependencies.
They link production source into small test programs with platform fakes.
Run them with `dotnet run`, not `dotnet test`.

The native checks exercise hidden Windows handles, not desktop switching. Use the manual
checklist below to verify those behaviors on the target Windows build.

## Build and run

On Windows with the .NET 10 SDK, from the repository root:

```powershell
.\tools\Test-On-Windows.ps1
```

The script builds the application and manual probe, then runs all four
managed suites and the native checks. It writes a transcript to a unique file in the user's temp
directory. It does not launch MVD/the probe, manipulate virtual desktops,
or restart Explorer.

Individual suites can also be run from the repository root:

```powershell
dotnet run --project tests/MaximizeToVirtualDesktop.PolicyTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.CleanupTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.AdmissionTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.SnapTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.NativeTests -c Release
```

| Suite | Scope | Not covered |
|---|---|---|
| PolicyTests | Native maximize intent, wrapping timestamps, hidden-window debounce, fallback policy | Win32/COM |
| CleanupTests | Production manager and tracker, delayed maximize, cancellation, retries, reentrancy and batched persistence | Real Shell deletion, migration, timers, file I/O and COM references |
| AdmissionTests | Production monitor and admission policy, fake event bursts, queued clicks and lifecycle deadlines | Native eligibility P/Invokes, real event delivery, Settings prelaunch |
| SnapTests | Monitor work area coverage, Z order, partial and obscured layouts, frame tolerance and tile limits | DWM, Shell COM |
| NativeTests | DWM frame bounds, hidden window exclusion, real owned popup and child HWNDs, idle hidden cmd console when the host exposes one | Foreground input, Shell COM, actual clicks |

A fake with a `cloaked` flag does not prove that the real DWM adapter works.
Likewise, fake Shell migration is a model to review, not evidence of actual
hidden-window migration on Windows.

## Manual Windows checklist (expected outcomes)

Use a disposable session or VM before testing input-lock scenarios. Record
Windows build/revision, architecture, monitor layout, MVD commit, trigger mode,
application version, repetitions, and observed result.

| Scenario | Expected outcome to verify |
|---|---|
| Old settings file or Reset Defaults | Snap layouts are off. Existing maximize and pin shortcuts still work. |
| Hotkey mode, two windows placed with Win+Z | Finishing the layout alone does nothing. Use the maximize hotkey on either tile. Both move to one desktop and keep their positions. Toggle either to return once. |
| Automatic mode, hover over maximize, choose an uneven layout and fill it with Snap Assist | No switch until the last slot is filled and the delay has elapsed. Check that restore does not trigger a new move. |
| Edge drag, Win+arrows or a 2×2 grid on a second monitor with a different DPI | Only windows on that monitor move. Moving a divider or minimizing a member on the new desktop keeps the group together. |
| Manually tile windows, then try again with manual layouts disabled | Hand-positioned windows qualify only when enabled. Native snaps work in both modes. |
| Set the limit to two, leave a gap, cover a tile, or pin a member | No automatic move of a three-window layout or a partial, obscured or pinned layout. |
| Close a non-focused member, hide it to tray, or use Restore All | The remaining windows return and only the shared temporary desktop is removed. |
| Native Shift+maximize in inverted mode, then release Shift | No extra virtual desktop |
| Click maximize on an owned popup and toggle a classic Command Prompt | The popup, not its owner, is targeted. An idle console does not block the toggle or cleanup |
| Maximize, drag-to-restore, drag, maximize again repeatedly | Input remains responsive; no deletion during move/size |
| Actual window destruction | Only the tracked temporary desktop is cleaned up |
| Close to tray, reopen same HWND | Hidden state preserved; reopening is on a valid fallback desktop |
| Short hide/show or Shell cloaking | No destructive close interpretation |
| Minimize to tray (window minimized, then hidden) | Temporary desktop is cleaned up like close-to-tray |
| Drag/click continuously while a desktop is being created or removed | Mouse input never stalls (hook runs on its own thread) |
| Move an already-maximized window with the hotkey | No extra maximize or forced 250 ms pause |
| Pin one window, then the entire app in Task View, and try the maximize hotkey in each case | No temporary desktop or pin changes; unpinning allows the next move |
| Move a normal window and immediately toggle again or select Restore All | The pending maximize cannot act on the restored window |
| Switch focus or desktops, drag, hide, pin, or minimize before the delayed maximize runs | No late focus grab, forced maximize or overwritten user placement. A canceled maximize of a normal window cleans up after input and cloaking end, even without another move. |
| Move several windows and use Restore All | Each available original desktop receives its own window. The recovery file retains only unresolved desktops |
| Switch to another desktop and generate frequent popup events | Unrelated popups do not postpone detection of a closed tracked window |
| Minimize; restore by title-bar drag | Minimized state or user's resulting rectangle is preserved |
| Background tracked window closes while using another desktop | Cleanup does not steal foreground focus |
| Initially maximized/background/cloaked Settings-like window | No automatic desktop creation |
| Eligible foreground normal-to-maximized transition | One automatic move, unless native intent opts out |
| Hide/show, activation, or identity change while a move is pending | Old automatic request cannot execute |
| Manual desktop removal, missing original desktop, Explorer restart | Record recovery behavior; do not assume this draft fixes all recovery paths |
| Single/multiple monitors, DPI changes, elevated windows, RDP | Record compatibility and possible conservative auto-detection misses |

The stricter automatic policy intentionally prefers missed automatic moves
over unsolicited moves. Explicit hotkey/mouse-hook toggles remain available.
No process-name blacklist is used for Settings. Distinguish an actual Settings
window moving from only a desktop/notification title saying Settings.

## Manual window probe

```powershell
dotnet run --project tools/WindowLifecycleProbe -c Release
```

Run MVD separately. The probe can hide to tray without destroying its HWND,
really quit, hide for 200 ms/3 seconds, or minimize. It logs its own HWND,
PID/TID, visible/iconic/cloak state to a temp file. It never creates or deletes
desktops itself. The three-second hide may intentionally exercise cleanup.

With Windows animations enabled, confirm the desktop slides on maximize and
restore by default. Uncheck **Settings → Behavior → Animate desktop switches**,
click OK and verify both directions are instant. Restart to check persistence.
Reset Defaults should restore the slide. A UI timer defers the maximize only
for windows that still need it. A slow slide gets up to one extra second for
the window to become visible and active.
Shell calls remain synchronous, and a trigger click can still wait on a
cross-process hit test. Compare input responsiveness on the same machine and
Windows build, including a slow or unresponsive target application. Keep the
results for each Windows build separate from the managed test results.
