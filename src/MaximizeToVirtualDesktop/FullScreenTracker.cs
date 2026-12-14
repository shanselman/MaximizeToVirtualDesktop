using System.Diagnostics;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

internal sealed record TrackingEntry(
    IntPtr Hwnd,
    Guid OriginalDesktopId,
    Guid TempDesktopId,
    int ProcessId,
    string? ProcessName,
    NativeMethods.WINDOWPLACEMENT OriginalPlacement);

/// <summary>
/// Thread-safe tracker for windows we've sent to virtual desktops.
/// All mutations happen on the UI thread via Control.BeginInvoke,
/// but we lock defensively anyway.
/// </summary>
internal sealed class FullScreenTracker
{
    private readonly Dictionary<IntPtr, TrackingEntry> _entries = new();
    private readonly Dictionary<Guid, TrackerPersistence.PersistedEntry> _cleanup = new();
    private readonly object _lock = new();

    public bool IsTracked(IntPtr hwnd)
    {
        lock (_lock) return _entries.ContainsKey(hwnd);
    }

    public TrackingEntry? Get(IntPtr hwnd)
    {
        lock (_lock) return _entries.GetValueOrDefault(hwnd);
    }

    public void Track(TrackingEntry entry)
    {
        lock (_lock)
        {
            _entries.Add(entry.Hwnd, entry);
        }
        PersistToDisk();
    }

    public static TrackerPersistence.PersistedEntry Snapshot(TrackingEntry entry) =>
        new(entry.TempDesktopId, entry.ProcessName, DateTime.UtcNow, entry.OriginalDesktopId);

    // A destroyed HWND can be reused before desktop removal succeeds.
    public TrackerPersistence.PersistedEntry QueueCleanup(TrackingEntry entry)
    {
        var pending = Snapshot(entry);
        lock (_lock)
        {
            if (ReferenceEquals(_entries.GetValueOrDefault(entry.Hwnd), entry)) _entries.Remove(entry.Hwnd);
            _cleanup[entry.TempDesktopId] = pending;
        }
        PersistToDisk();
        return pending;
    }

    public void LoadCleanup()
    {
        lock (_lock)
            foreach (var entry in TrackerPersistence.Load())
                _cleanup[entry.TempDesktopId] = entry;
    }

    public IReadOnlyList<TrackerPersistence.PersistedEntry> PendingCleanup()
    {
        lock (_lock) return _cleanup.Values.ToList();
    }

    public void CompleteCleanup(Guid id)
    {
        lock (_lock)
        {
            _cleanup.Remove(id);
            var active = _entries.Values.FirstOrDefault(e => e.TempDesktopId == id);
            if (active != null) _entries.Remove(active.Hwnd);
        }
        PersistToDisk();
    }

    public void ClearAll()
    {
        lock (_lock)
        {
            _cleanup.Clear();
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

    public int Count
    {
        get { lock (_lock) return _entries.Count; }
    }

    private void PersistToDisk()
    {
        List<TrackerPersistence.PersistedEntry> snapshot;
        lock (_lock)
        {
            snapshot = _entries.Values.Select(Snapshot).Concat(_cleanup.Values).ToList();
        }
        TrackerPersistence.Save(snapshot);
    }
}
