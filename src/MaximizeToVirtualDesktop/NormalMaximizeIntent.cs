namespace MaximizeToVirtualDesktop;

internal readonly record struct WindowIdentity(IntPtr Hwnd, int ProcessId, uint ThreadId)
{
    public bool IsValid => Hwnd != IntPtr.Zero && ProcessId != 0 && ThreadId != 0;
}

/// <summary>Remembers a native maximize-button click across asynchronous WinEvents.</summary>
internal sealed class NormalMaximizeIntent
{
    private const int PendingLifetimeMs = 2000;
    private readonly record struct Intent(WindowIdentity Window, uint ClickTime, bool SawMaximized);
    private readonly Dictionary<IntPtr, Intent> _intents = new();
    private int _inFlight;

    // Only this count crosses threads. Keep invalidations ordered while a native
    // click is in the UI queue but not yet present in the UI-owned dictionary.
    internal void BeginPost() => Interlocked.Increment(ref _inFlight);
    internal void EndPost() => Interlocked.Decrement(ref _inFlight);
    internal bool MayHaveIntent(IntPtr hwnd)
        => Volatile.Read(ref _inFlight) != 0 || HasIntent(hwnd);

    // All dictionary access stays on the UI thread.
    public void Remember(WindowIdentity window, uint clickTime, bool alreadyMaximized)
    {
        foreach (var pair in _intents)
        {
            if (!pair.Value.SawMaximized
                && unchecked((int)(clickTime - pair.Value.ClickTime)) > PendingLifetimeMs)
                _intents.Remove(pair.Key);
        }
        _intents[window.Hwnd] = new(window, clickTime, alreadyMaximized);
    }

    public bool Observe(WindowIdentity window, bool maximized, uint eventTime)
    {
        if (!_intents.TryGetValue(window.Hwnd, out var intent)) return false;
        if (intent.Window != window)
        {
            _intents.Remove(window.Hwnd);
            return false;
        }

        // WinEvent timestamps and MSLLHOOKSTRUCT.time are wrapping 32-bit tick counts.
        // A queued event from before this click must not consume the newer intent.
        int elapsed = unchecked((int)(eventTime - intent.ClickTime));
        if (elapsed < 0) return maximized;

        if (intent.SawMaximized)
        {
            if (!maximized) _intents.Remove(window.Hwnd);
            return maximized;
        }
        if (elapsed > PendingLifetimeMs)
        {
            _intents.Remove(window.Hwnd);
            return false;
        }
        if (maximized)
            _intents[window.Hwnd] = intent with { SawMaximized = true };
        return maximized;
    }

    public bool HasIntent(IntPtr hwnd) => _intents.ContainsKey(hwnd);

    public void Forget(IntPtr hwnd) => _intents.Remove(hwnd);

    public void Clear() => _intents.Clear();
}
