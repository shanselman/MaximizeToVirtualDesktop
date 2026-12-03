using System.Diagnostics;
using System.Runtime.InteropServices;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed record TrackingEntry(
    IntPtr Hwnd,
    Guid OriginalDesktopId,
    Guid TempDesktopId,
    IVirtualDesktop TempDesktop,
    string? ProcessName,
    NativeMethods.WINDOWPLACEMENT OriginalPlacement,
    WindowIdentity Identity);

/// <summary>
/// Thread-safe tracker for windows we've sent to virtual desktops.
/// All mutations happen on the UI thread via Control.BeginInvoke,
/// but we lock defensively anyway.
/// </summary>
internal sealed class FullScreenTracker
{
    private readonly Dictionary<IntPtr, TrackingEntry> _entries = new();
    private readonly object _lock = new();

    public bool IsTracked(IntPtr hwnd)
    {
        lock (_lock) return _entries.ContainsKey(hwnd);
    }

    public TrackingEntry? Get(IntPtr hwnd)
    {
        lock (_lock) return _entries.GetValueOrDefault(hwnd);
    }

    public void Track(IntPtr hwnd, Guid originalDesktopId, Guid tempDesktopId,
        IVirtualDesktop tempDesktop, string? processName,
        NativeMethods.WINDOWPLACEMENT originalPlacement)
    {
        lock (_lock)
        {
            _entries[hwnd] = new TrackingEntry(hwnd, originalDesktopId, tempDesktopId,
                tempDesktop, processName, originalPlacement, NativeMethods.ReadWindowIdentity(hwnd));
            Trace.WriteLine($"FullScreenTracker: Now tracking {hwnd} (total: {_entries.Count})");
        }
        PersistToDisk();
    }

    public TrackingEntry? Untrack(IntPtr hwnd)
    {
        TrackingEntry? entry;
        lock (_lock)
        {
            if (_entries.Remove(hwnd, out entry))
            {
                Trace.WriteLine($"FullScreenTracker: Untracked {hwnd} (total: {_entries.Count})");
            }
            else
            {
                return null;
            }
        }
        PersistToDisk();
        return entry;
    }

    public bool TryUntrack(TrackingEntry expected)
    {
        lock (_lock)
        {
            if (!_entries.TryGetValue(expected.Hwnd, out var current)
                || !ReferenceEquals(current, expected)) return false;
            _entries.Remove(expected.Hwnd);
        }
        PersistToDisk();
        return true;
    }

    /// <summary>
    /// Clear all entries, releasing COM references. Called when Explorer restarts
    /// (Windows destroys all virtual desktops, making our tracked refs stale).
    /// </summary>
    public void ClearAll()
    {
        lock (_lock)
        {
            foreach (var entry in _entries.Values)
            {
                try { Marshal.ReleaseComObject(entry.TempDesktop); } catch { }
            }
            var count = _entries.Count;
            _entries.Clear();
            Trace.WriteLine($"FullScreenTracker: Cleared {count} stale entries (Explorer restart).");
        }
        TrackerPersistence.Delete();
    }

    /// <summary>Returns all tracked entries (snapshot).</summary>
    public IReadOnlyList<TrackingEntry> GetAll()
    {
        lock (_lock) return _entries.Values.ToList();
    }

    /// <summary>Returns tracked window handles whose windows no longer exist.</summary>
    public IReadOnlyList<IntPtr> GetStaleHandles()
    {
        lock (_lock)
        {
            return _entries.Values
                .Where(entry => !NativeMethods.MatchesWindow(entry.Identity))
                .Select(entry => entry.Hwnd)
                .ToList();
        }
    }

    public int Count
    {
        get { lock (_lock) return _entries.Count; }
    }

    private void PersistToDisk()
    {
        List<TrackerPersistence.PersistedEntry> snapshot;
        lock (_lock)
        {
            snapshot = _entries.Values.Select(e =>
                new TrackerPersistence.PersistedEntry(e.TempDesktopId, e.ProcessName, DateTime.UtcNow)).ToList();
        }
        TrackerPersistence.Save(snapshot);
    }
}
