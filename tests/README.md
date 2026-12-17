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

The script builds the application and manual probe, then runs all three
managed suites and the native checks. It writes a transcript to a unique file in the user's temp
directory. It does not launch MVD/the probe, manipulate virtual desktops,
or restart Explorer.

Individual suites can also be run from the repository root:

```powershell
dotnet run --project tests/MaximizeToVirtualDesktop.PolicyTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.CleanupTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.AdmissionTests -c Release
dotnet run --project tests/MaximizeToVirtualDesktop.NativeTests -c Release
```

| Suite | Scope | Not covered |
|---|---|---|
| PolicyTests | Native maximize intent, wrapping timestamps, hidden-window debounce, fallback policy | Win32/COM |
| CleanupTests | Production settings JSON, manager and tracker, animation combinations, rollback, cancellation, retries, reentrancy and batched persistence | Real Shell deletion, migration, timers, file I/O and COM references |
| AdmissionTests | Production monitor and admission policy, fake event bursts, queued clicks and lifecycle deadlines | Native eligibility P/Invokes, real event delivery, Settings prelaunch |
| NativeTests | Real owned popup and child HWNDs, per-window DWM transitions when readable, idle hidden cmd console when the host exposes one | Foreground input, Shell COM, actual clicks |

A fake with a `cloaked` flag does not prove that the real DWM adapter works.
Likewise, fake Shell migration is a model to review, not evidence of actual
hidden-window migration on Windows.

## Manual Windows checklist (expected outcomes)

Use a disposable session or VM before testing input-lock scenarios. Record
Windows build/revision, architecture, monitor layout, MVD commit, trigger mode,
application version, repetitions, and observed result.

| Scenario | Expected outcome to verify |
|---|---|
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

## Animation checks

With Windows animations enabled, use **Settings → Behavior** to test a normal
window with both the hotkey and Shift+click. Toggle back after each test and
check the original desktop and window bounds. Record any flash or second zoom.

| Animate desktop switches | Animate window maximization | Expected behavior |
|---|---|---|
| On | Off (default) | Slide in with the window already maximized, slide back on restore |
| Off | Off | No slide or deliberate wait for a zoom |
| On | On | Slide first, then show the normal Windows maximize effect |
| Off | On | Switch directly and maximize as soon as the target is ready |

Restart to check persistence. Load settings saved before this option existed
and check that the old slide preference survives. Reset Defaults should turn
the slide on and window maximization animation off. After restoring, verify
that an ordinary maximize still uses the application's original effects.
If Windows cannot prepare the window while hidden or safely suppress its
transition, record the app and OS build where an effect remains visible.

Shell calls remain synchronous, and a trigger click can still wait on a
cross-process hit test. Compare input responsiveness on the same machine and
Windows build, including a slow or unresponsive target application. Keep the
results for each Windows build separate from the managed test results.
