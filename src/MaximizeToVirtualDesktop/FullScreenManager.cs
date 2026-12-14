using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed class FullScreenManager : IDisposable
{
    private readonly VirtualDesktopService _vds;
    private readonly FullScreenTracker _tracker;
    private readonly AppSettings _settings;
    private readonly System.Windows.Forms.Timer _delay = new() { Interval = 250 };
    private sealed record MaximizeRequest(IntPtr Hwnd, int ProcessId, Guid OriginalDesktopId,
        NativeMethods.WINDOWPLACEMENT Placement, bool Elevated);
    private MaximizeRequest? _pending;
    private readonly HashSet<Guid> _retryRestore = new();
    private bool _busy;
    private bool _disposed;

    public FullScreenManager(VirtualDesktopService vds, FullScreenTracker tracker, AppSettings settings)
    {
        _vds = vds;
        _tracker = tracker;
        _settings = settings;
        _delay.Tick += (_, _) =>
        {
            _delay.Stop();
            if (_pending is not { } request) return;
            _pending = null;
            Run(() => FinishMaximize(request));
        };
    }

    public bool IsBusy => _busy || _pending != null || _disposed;

    private void Run(Action operation)
    {
        if (IsBusy) return;
        _busy = true;
        try { operation(); }
        finally { _busy = false; }
    }

    private static bool IsSameWindow(IntPtr hwnd, int processId) =>
        NativeMethods.GetWindowThreadProcessId(hwnd, out int current) != 0 && current == processId;

    public void Toggle(IntPtr hwnd) => Run(() =>
    {
        if (_tracker.Get(hwnd) is { } entry)
            Restore(entry);
        else
            BeginMaximize(hwnd);
    });

    private bool CanMove(IntPtr hwnd)
    {
        var pinned = _vds.IsWindowPinned(hwnd, includeApp: true);
        if (pinned == false) return true;
        NotificationOverlay.ShowNotification("Cannot move window", pinned == true
            ? "Unpin the window or app in Task View first."
            : "Could not verify pin status.", hwnd);
        return false;
    }

    private void BeginMaximize(IntPtr hwnd)
    {
        if (NativeMethods.GetWindowThreadProcessId(hwnd, out int pid) == 0
            || !NativeMethods.IsWindowVisible(hwnd) || !CanMove(hwnd)
            || _vds.GetDesktopIdForWindow(hwnd) is not Guid original) return;

        var placement = NativeMethods.WINDOWPLACEMENT.Default;
        if (!NativeMethods.GetWindowPlacement(hwnd, ref placement)) return;
        var request = new MaximizeRequest(hwnd, pid, original, placement, NativeMethods.IsWindowElevated(hwnd));
        if (request.Elevated || placement.showCmd == NativeMethods.SW_MAXIMIZE)
        {
            FinishMaximize(request);
            return;
        }

        // No temporary desktop or COM reference is held across the animation.
        _pending = request;
        NativeMethods.ShowWindow(hwnd, NativeMethods.SW_MAXIMIZE);
        _delay.Start();
    }

    private static void UndoMaximize(MaximizeRequest request)
    {
        if (request.Elevated || request.Placement.showCmd == NativeMethods.SW_MAXIMIZE
            || !IsSameWindow(request.Hwnd, request.ProcessId)
            || !NativeMethods.IsWindowVisible(request.Hwnd)) return;
        var current = NativeMethods.WINDOWPLACEMENT.Default;
        if (!NativeMethods.GetWindowPlacement(request.Hwnd, ref current)
            || current.showCmd != NativeMethods.SW_MAXIMIZE) return;
        var placement = request.Placement;
        NativeMethods.SetWindowPlacement(request.Hwnd, ref placement);
    }

    private void FinishMaximize(MaximizeRequest request)
    {
        var hwnd = request.Hwnd;
        if (!IsSameWindow(hwnd, request.ProcessId) || !NativeMethods.IsWindowVisible(hwnd)) return;
        var current = NativeMethods.WINDOWPLACEMENT.Default;
        if (!request.Elevated && (!NativeMethods.GetWindowPlacement(hwnd, ref current)
            || current.showCmd != NativeMethods.SW_MAXIMIZE)) return;
        if (!CanMove(hwnd) || _vds.GetDesktopIdForWindow(hwnd) != request.OriginalDesktopId
            || _vds.GetCurrentDesktopId() != request.OriginalDesktopId)
        {
            UndoMaximize(request);
            return;
        }

        var (temp, id) = _vds.CreateDesktop();
        if (temp == null || id == null)
        {
            UndoMaximize(request);
            return;
        }
        try
        {
            var name = GetWindowLabel(hwnd);
            if (name != null) _vds.SetDesktopName(temp, $"[MVD] {name}");
            var entry = new TrackingEntry(hwnd, request.OriginalDesktopId, id.Value,
                request.ProcessId, name, request.Placement);
            _tracker.Track(entry);
            if (!IsSameWindow(hwnd, request.ProcessId) || !_vds.MoveWindowToDesktop(hwnd, temp)
                || !_vds.SwitchToDesktop(temp))
            {
                // Removal with an explicit fallback also rolls back a successful move.
                TryCleanup(_tracker.QueueCleanup(entry));
                UndoMaximize(request);
                return;
            }

            NativeMethods.SetForegroundWindow(hwnd);
            if (_settings.ShowSwitchPopup)
            {
                if (request.Elevated)
                    NotificationOverlay.ShowNotification("⚠ Elevated Window", "Press Win+↑ to maximize", hwnd);
                else
                    NotificationOverlay.ShowNotification("→ Virtual Desktop", name ?? "", hwnd);
            }
        }
        finally { Marshal.ReleaseComObject(temp); }
    }

    public void Restore(IntPtr hwnd) => Run(() =>
    {
        if (_tracker.Get(hwnd) is { } entry) Restore(entry);
    });

    private void Restore(TrackingEntry entry)
    {
        var hwnd = entry.Hwnd;
        if (!IsSameWindow(hwnd, entry.ProcessId))
        {
            TryCleanup(_tracker.QueueCleanup(entry));
            return;
        }
        if (!NativeMethods.IsWindowVisible(hwnd))
        {
            // Hidden tray windows may no longer have an IApplicationView. Never show
            // or move them: Windows relocates them when it removes their desktop.
            TryCleanup(FullScreenTracker.Snapshot(entry));
            return;
        }

        if (!CanMove(hwnd)) return;
        _retryRestore.Add(entry.TempDesktopId);
        var original = _vds.FindDesktop(entry.OriginalDesktopId);
        if (original == null) return;
        try
        {
            var current = _vds.GetCurrentDesktopId();
            if (current == null || !IsSameWindow(hwnd, entry.ProcessId)
                || !_vds.MoveWindowToDesktop(hwnd, original)) return;

            if (current == entry.TempDesktopId && !_vds.SwitchToDesktop(original))
            {
                var temp = _vds.FindDesktop(entry.TempDesktopId);
                try
                {
                    if (temp == null || !IsSameWindow(hwnd, entry.ProcessId)
                        || !_vds.MoveWindowToDesktop(hwnd, temp))
                        Trace.WriteLine($"Restore compensation failed for {hwnd}; retaining session.");
                }
                finally { if (temp != null) Marshal.ReleaseComObject(temp); }
                return;
            }

            if (IsSameWindow(hwnd, entry.ProcessId) && NativeMethods.IsWindowVisible(hwnd))
            {
                bool minimized = NativeMethods.IsIconic(hwnd);
                if (!RestoreWindowPlacement(entry, minimized)) return;
                if (!minimized && (current == entry.TempDesktopId || current == entry.OriginalDesktopId))
                    NativeMethods.SetForegroundWindow(hwnd);
                if (_settings.ShowSwitchPopup)
                    NotificationOverlay.ShowNotification("← Restored", entry.ProcessName ?? "", hwnd);
            }
            _retryRestore.Remove(entry.TempDesktopId);
            TryCleanup(_tracker.QueueCleanup(entry));
        }
        finally { Marshal.ReleaseComObject(original); }
    }

    private static bool RestoreWindowPlacement(TrackingEntry entry, bool minimized)
    {
        var placement = entry.OriginalPlacement;
        if (minimized)
        {
            if (placement.showCmd != NativeMethods.SW_MAXIMIZE)
                placement.flags &= ~NativeMethods.WPF_RESTORETOMAXIMIZED;
            placement.showCmd = NativeMethods.SW_SHOWMINNOACTIVE;
        }
        else
        {
            var current = NativeMethods.WINDOWPLACEMENT.Default;
            if (!NativeMethods.GetWindowPlacement(entry.Hwnd, ref current)) return false;
            // A completed title-bar drag already chose the new normal bounds.
            if (current.showCmd != NativeMethods.SW_MAXIMIZE) return true;
            placement.showCmd = NativeMethods.SW_SHOWNORMAL;
        }
        return NativeMethods.SetWindowPlacement(entry.Hwnd, ref placement);
    }

    public void HandleWindowDestroyed(IntPtr hwnd, TrackingEntry? entry)
    {
        if (_pending?.Hwnd == hwnd)
        {
            _delay.Stop();
            _pending = null;
        }
        if (entry == null || !ReferenceEquals(_tracker.Get(hwnd), entry)) return;
        _retryRestore.Remove(entry.TempDesktopId);
        var cleanup = _tracker.QueueCleanup(entry);
        Run(() => TryCleanup(cleanup));
    }

    private void TryCleanup(TrackerPersistence.PersistedEntry entry)
    {
        var temp = _vds.FindDesktop(entry.TempDesktopId);
        if (temp == null) return;
        IVirtualDesktop? original = null;
        try
        {
            if (entry.OriginalDesktopId is Guid id)
            {
                original = _vds.FindDesktop(id);
                if (original == null || _vds.GetCurrentDesktopId() is not Guid current) return;
                if (current == entry.TempDesktopId && !_vds.SwitchToDesktop(original)) return;
            }
            if (_vds.RemoveDesktop(temp, original))
            {
                _retryRestore.Remove(entry.TempDesktopId);
                _tracker.CompleteCleanup(entry.TempDesktopId);
            }
        }
        finally
        {
            if (original != null) Marshal.ReleaseComObject(original);
            Marshal.ReleaseComObject(temp);
        }
    }

    public void CancelPending()
    {
        _delay.Stop();
        if (_pending is { } request) UndoMaximize(request);
        _pending = null;
    }

    public void RestoreAll()
    {
        CancelPending();
        Run(() =>
        {
            foreach (var pending in _tracker.PendingCleanup()) TryCleanup(pending);
            foreach (var entry in _tracker.GetAll())
            {
                try { Restore(entry); }
                catch (Exception ex) { Trace.WriteLine($"Failed to restore {entry.Hwnd}: {ex.Message}"); }
            }
        });
    }

    public void CleanupStaleEntries() => Run(() =>
    {
        foreach (var entry in _tracker.GetAll())
        {
            if (!IsSameWindow(entry.Hwnd, entry.ProcessId)) _tracker.QueueCleanup(entry);
            else if (_retryRestore.Contains(entry.TempDesktopId)) Restore(entry);
        }
        foreach (var pending in _tracker.PendingCleanup()) TryCleanup(pending);
    });

    /// <summary>
    /// Label for a window: its own caption, else its process name.
    /// Process.MainWindowTitle enumerated every top-level window and took a full process
    /// snapshot on each call, and it named the process's main window rather than the one
    /// being moved. InternalGetWindowText reads the stored caption directly and never sends
    /// WM_GETTEXT, so a hung application cannot block the UI thread here.
    /// </summary>
    private static string? GetWindowLabel(IntPtr hwnd)
    {
        try
        {
            var buffer = new StringBuilder(256);
            int length = InternalGetWindowText(hwnd, buffer, buffer.Capacity);
            if (length > 0)
            {
                var title = buffer.ToString(0, Math.Min(length, buffer.Length)).Trim();
                if (title.Length > 0) return title;
            }

            NativeMethods.GetWindowThreadProcessId(hwnd, out int processId);
            using var process = Process.GetProcessById(processId);
            return process.ProcessName;
        }
        catch
        {
            return null; // Non-critical: the label is cosmetic.
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int InternalGetWindowText(IntPtr hwnd, StringBuilder text, int maxCount);

    public void PinToggle(IntPtr hwnd) => Run(() =>
    {
        if (!NativeMethods.IsWindow(hwnd)) return;
        var message = _vds.IsWindowPinned(hwnd) switch
        {
            true => _vds.UnpinWindow(hwnd) ? "📌 Unpinned" : "⚠ Unpin Failed",
            false => _vds.PinWindow(hwnd) ? "📌 Pinned to All Desktops" : "⚠ Pin Failed",
            null => "⚠ Pin status unavailable"
        };
        NotificationOverlay.ShowNotification(message, GetWindowLabel(hwnd) ?? "", hwnd);
    });

    public void Dispose()
    {
        _disposed = true;
        CancelPending();
        _delay.Dispose();
    }
}
