using System.Diagnostics;
using System.Runtime.InteropServices;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed record TrackingEntry(
    WindowIdentity Identity,
    Guid OriginalDesktopId,
    Guid TempDesktopId,
    IVirtualDesktop TempDesktop,
    string? ProcessName,
    NativeMethods.WINDOWPLACEMENT OriginalPlacement,
    bool IsSnapLayout = false)
{
    public IntPtr Hwnd => Identity.Hwnd;
}

/// <summary>
/// Thread-safe tracker for windows we've sent to virtual desktops.
/// All mutations happen on the UI thread via Control.BeginInvoke,
/// but we lock defensively anyway.
/// </summary>
internal sealed class FullScreenTracker
{
    private readonly Dictionary<IntPtr, TrackingEntry> _entries = new();
    private readonly object _lock = new();
    private int _removalBatchDepth;
    private bool _removalsPending;

    public bool IsTracked(IntPtr hwnd)
    {
        lock (_lock) return _entries.ContainsKey(hwnd);
    }

    public TrackingEntry? Get(IntPtr hwnd)
    {
        lock (_lock) return _entries.GetValueOrDefault(hwnd);
    }

    public void Track(TrackingEntry entry) => TrackDesktop([entry]);

    // A layout owns one Shell desktop and one COM reference, but each HWND
    // needs its own identity for event routing and lifecycle checks.
    public void TrackDesktop(TrackingEntry[] entries)
    {
        lock (_lock)
        {
            foreach (var entry in entries)
                _entries[entry.Hwnd] = entry;
            Trace.WriteLine($"FullScreenTracker: Tracking {entries.Length} new window(s) (total: {_entries.Count})");
        }
        // Always save new ownership immediately, even during a batch.
        PersistToDisk();
    }

    // A crash during Restore All can leave already-removed IDs in the file.
    // Recovery checks existence. It must never lose an ID that we still own.
    internal void BatchRemovals(Action remove)
    {
        lock (_lock) _removalBatchDepth++;
        try { remove(); }
        finally
        {
            bool flush;
            lock (_lock) flush = --_removalBatchDepth == 0 && _removalsPending;
            if (flush) PersistToDisk();
        }
    }

    public bool TryUntrack(TrackingEntry expected)
    {
        lock (_lock)
        {
            if (!_entries.TryGetValue(expected.Hwnd, out var current)
                || !ReferenceEquals(current, expected)) return false;
            _entries.Remove(expected.Hwnd);
            if (expected.IsSnapLayout)
            {
                foreach (var entry in _entries.Values)
                    if (entry.TempDesktopId == expected.TempDesktopId) _entries.Remove(entry.Hwnd);
            }
            if (_removalBatchDepth > 0)
            {
                _removalsPending = true;
                return true;
            }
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
            foreach (var entry in _entries.Values.DistinctBy(e => e.TempDesktopId))
            {
                try { Marshal.ReleaseComObject(entry.TempDesktop); } catch { }
            }
            var count = _entries.Count;
            _entries.Clear();
            _removalsPending = false;
            Trace.WriteLine($"FullScreenTracker: Cleared {count} stale entries (Explorer restart).");
        }
        TrackerPersistence.Delete();
    }

    /// <summary>Returns all tracked entries (snapshot).</summary>
    public IReadOnlyList<TrackingEntry> GetAll()
    {
        lock (_lock) return _entries.Values.ToArray();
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
            _removalsPending = false;
            snapshot = new(_entries.Count);
            var now = DateTime.UtcNow;
            foreach (var entry in _entries.Values.DistinctBy(e => e.TempDesktopId))
                snapshot.Add(new(entry.TempDesktopId, entry.ProcessName, now));
        }
        TrackerPersistence.Save(snapshot);
    }
}
