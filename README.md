# MaximizeToVirtualDesktop

Bring macOS's green-button "maximize to full-screen virtual desktop" behavior to Windows 11.

When triggered, the foreground window is moved to a brand-new virtual desktop and maximized. Closing, un-maximizing, or toggling the hotkey again restores everything — the window returns to its original desktop and size, and the temporary desktop is removed.

![MaximizeToVirtualDesktop demo](img/maximizetovd_compressed.gif)

## Usage

| Trigger | How |
|---------|-----|
| **Hotkey** | `Ctrl + Alt + Shift + X` — toggles the foreground window |
| **Shift + Click** | Hold `Shift` and click a window's maximize button |

The app runs in the system tray. Right-click the tray icon for options:
- **Restore All** — brings all windows back and removes temp desktops
- **How to Use** — shows usage instructions
- **Settings** — configure hotkeys and switch popups. To skip the Windows slide animation, uncheck **Behavior → Animate desktop switches**.
- **Check for Updates** — checks for new releases on GitHub
- **Exit** — restores all windows, then exits

### Move a complete layout to its own desktop

Open **Settings → Snap layouts**. Choose how to move a group, then fill one monitor's working area with two to six windows. Hover over a maximize button or press `Win + Z` to choose a layout, use the Windows snap shortcuts, or drag the windows into position. The taskbar can stay visible.

| Move to new desktop | Behavior |
|---|---|
| **Off** (default) | Keep the original single-window behavior. |
| **Maximize hotkey only** | Focus a tile and press the maximize hotkey (default `Ctrl + Alt + Shift + X`). If no complete layout matches, the hotkey maximizes just the focused window. |
| **Automatically or with the maximize hotkey** | After a move or resize settles, move a complete layout automatically. The same hotkey is also available. |

- Set **Maximum windows** to 2 for pairs only, or up to 6 for larger layouts. Uneven splits and grids work too.
- **Auto delay (ms)** controls how long to wait after the last change, from 200 to 2,000 ms (default 600).
- Leave **Include manually tiled windows** checked for custom layouts. Uncheck it to require Windows to report every tile as [arranged](https://learn.microsoft.com/windows/win32/api/winuser/nf-winuser-iswindowarranged).

MVD checks the visible window frames on the focused monitor. Small seams are allowed. A large gap, a window covering part of a tile, or a missing tile prevents a match. Windows must be movable, resizable, unpinned and on the current desktop. The app moves them together without maximizing them. It does not create or save Windows Snap Groups.

You can resize or minimize windows on the new desktop. Press the hotkey on **any member** or choose **Restore All** to return the group. Closing a member or hiding it to the tray also returns the remaining windows. Switching off layout detection leaves the return controls available. To send a single window from an unmanaged layout, use the configured maximize-button gesture.

## How It Works

1. **Maximize** — moves the selected window to its own `[MVD]` desktop, switches with the Windows slide animation by default, then maximizes it if needed. Windows and apps pinned to all desktops stay put. Unpin them in Task View first.
2. **Auto-restore on un-maximize** — if you restore/un-maximize a tracked window, it's automatically sent back to its original desktop and the temp desktop is cleaned up. Returning from the active temporary desktop respects the same animation preference. Background cleanup doesn't switch desktops.
3. **Auto-restore on close** — closing a tracked window triggers the same cleanup.
4. **Toggle** — pressing the hotkey on an already-tracked window restores it.
5. **Crash recovery** — if the app is killed or crashes, orphaned desktops are automatically cleaned up on next launch.

## Requirements

- **Windows 11** (any version — 21H2 through 24H2+)
- Self-contained — no .NET installation required

The app auto-detects your Windows build and selects the correct COM vtable layout. If a future Windows update breaks things, the app enters degraded mode and checks for updates automatically.

### Shift+Click Compatibility

Shift+Click works wherever Windows 11 Snap Layouts works — apps that correctly handle `WM_NCHITTEST` and return `HTMAXBUTTON`. This includes:

| App | Works? |
|-----|--------|
| Notepad, Explorer, traditional Win32 | ✅ |
| Windows Terminal (WinUI) | ✅ |
| VS Code (Electron 13+) | ✅ |
| Visual Studio | ✅ |
| Apps with fully custom title bars | ❌ (use hotkey) |

The hotkey **always** works, regardless of the window type.

## Building

```bash
dotnet build
```

### Single-file publish

```bash
dotnet publish -c Release -r win-x64 --self-contained -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true
```

## Architecture

```
src/MaximizeToVirtualDesktop/
├── Program.cs                  Entry point, single-instance Mutex
├── TrayApplication.cs          System tray, hotkey, lifecycle owner
├── FullScreenManager.cs        Orchestrator with rollback on every step
├── FullScreenManager.SnapLayouts.cs  Shared desktop creation and group rollback
├── SnapLayoutMatcher.cs        Visible work area coverage and overlap checks
├── FullScreenTracker.cs        Thread-safe hwnd → tracking state map
├── VirtualDesktopService.cs    COM wrapper, 4 operations, Explorer restart recovery
├── WindowMonitor.cs            SetWinEventHook for close/un-maximize detection
├── MaximizeButtonHook.cs       WH_MOUSE_LL for Shift+Click on maximize button
├── TrackerPersistence.cs       JSON crash recovery in %LOCALAPPDATA%
└── Interop/
    ├── NativeMethods.cs        P/Invoke declarations
    ├── SnapLayoutNative.cs     DWM frames and eligible top-level windows
    ├── VirtualDesktopCom.cs    Vendored COM interfaces (from MScholtes/VirtualDesktop)
    └── DesktopManagerAdapter.cs Multi-version COM vtable adapter
```

**Zero NuGet dependencies.** COM interop declarations are vendored from [MScholtes/VirtualDesktop](https://github.com/MScholtes/VirtualDesktop) (MIT license, actively maintained). The app ships two vtable layouts (pre-24H2 and 24H2+) and auto-selects the correct one with a smoke test fallback.

## Design Principles

1. **Reliable over featureful** — every code path handles failure. No crashes, no orphaned desktops, no stuck windows. If something goes wrong, roll back to the state before we touched anything.
2. **Tight** — one project, zero packages, 9 files. Each file has one job.
3. **Clean** — `IDisposable` on every native resource. No fire-and-forget. All WinEvent callbacks marshal to the UI thread.

## Known Limitations

- **Elevated windows** — cannot move windows running as Administrator from a non-elevated instance.
- **App crash** — if the app crashes, temporary desktops are cleaned up automatically on next launch. They're prefixed with `[MVD]` in Task View for easy manual identification.

## The Virtual Desktop GUID Problem

Microsoft's Virtual Desktop feature has a proper, documented COM interface — `IVirtualDesktopManager` — but it can only tell you *which* desktop a window is on and move a window *you own* between desktops. The actually useful operations — creating desktops, switching desktops, moving *any* window, naming desktops — all live behind **undocumented COM interfaces** like `IVirtualDesktopManagerInternal` and `IVirtualDesktop`.

The problem? **Microsoft changes the interface GUIDs with nearly every major Windows update.** Not the methods. Not the signatures. Just the GUIDs. This means every app that uses virtual desktop automation — this one, [Peach](https://peachapp.net), [FancyWM](https://github.com/FancyWM/fancywm), and dozens of others — breaks silently 2-3 times a year and has to scramble to update hardcoded GUIDs.

This is the single biggest fragility in this app. When it breaks, the app shows an error dialog on startup saying "Failed to initialize Virtual Desktop COM interface." The fix is straightforward but shouldn't be necessary:

### How to update the GUIDs

1. Check [MScholtes/VirtualDesktop](https://github.com/MScholtes/VirtualDesktop) — Markus Scholtes maintains per-build interface files (e.g., `VirtualDesktop11-24H2.cs`) and typically updates within days of a new Windows build. Huge thanks to him for doing this thankless work for the entire community.
2. If it's a **vtable change** (new/removed methods, same GUIDs), add a new adapter class in `DesktopManagerAdapter.cs` and a new COM interface in `VirtualDesktopCom.cs`.
3. If it's a **GUID change**, update the GUIDs on the affected interfaces.
4. The fragile GUIDs are on these interfaces:

| Interface | What it does | Stable? |
|-----------|-------------|---------|
| `IVirtualDesktopManager` | Check/move owned windows | ✅ Documented, stable since Win10 |
| `IServiceProvider10` | Standard COM service lookup | ✅ Stable |
| `IObjectArray` | Standard COM collection | ✅ Stable |
| `IVirtualDesktop` | Desktop identity, name, wallpaper | ⚠️ **Breaks with Windows updates** |
| `IVirtualDesktopManagerInternal` | Create, switch, move, remove desktops | ⚠️ **Breaks with Windows updates** |
| `IApplicationView` | Window view for cross-process moves | ⚠️ **Breaks with Windows updates** |
| `IApplicationViewCollection` | Get views by window handle | ⚠️ **Breaks with Windows updates** |

### Dear Microsoft

Please stabilize the Virtual Desktop COM interfaces or provide a proper public API. Every third-party virtual desktop tool in the ecosystem depends on reverse-engineered GUIDs that break with every update. A stable API for creating, switching, naming, and moving windows between virtual desktops would eliminate an entire class of fragility. [PowerToys has asked for this too](https://github.com/microsoft/PowerToys/issues/13993).

## Prior Art & Credits

- **[Markus Scholtes (MScholtes/VirtualDesktop)](https://github.com/MScholtes/VirtualDesktop)** — the COM interface definitions we vendor are from his project (MIT license). He does the hard work of reverse-engineering and publishing updated GUIDs for every Windows build. This app and many others wouldn't be possible without his work.
- [Peach](https://peachapp.net) — MS Store app with similar hotkey UX
- PowerToys feature requests [#13993](https://github.com/microsoft/PowerToys/issues/13993), [#21597](https://github.com/microsoft/PowerToys/issues/21597)

## License

MIT

---

*Credit to Kieran Mockford for the original idea. May he rest in peace.*
