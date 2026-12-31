namespace MaximizeToVirtualDesktop;

/// <summary>A callback-time observation; eligibility is rechecked before acting.</summary>
internal readonly record struct AutomaticMaximizeSnapshot(
    WindowIdentity Window, bool Maximized, bool Eligible, string Reason);

internal readonly record struct AutomaticMaximizeRequest(
    WindowIdentity Window, long Due, long Expires, uint EventTime);

/// <summary>
/// Admit only an observed non-maximized -> maximized transition of an eligible
/// foreground window. A first observation, SHOW, activation, or resize of an
/// already-maximized window is not evidence of a new maximize operation.
/// This is deliberately conservative; an explicit MVD toggle remains available.
/// All access is on the UI thread. The state is bounded to one foreground window.
/// </summary>
internal sealed class AutomaticMaximizePolicy
{
    private const int DelayMs = 200;
    private const int LifetimeMs = 2000;
    private WindowIdentity _window;
    private bool _known;
    private bool _maximized;
    public AutomaticMaximizeRequest? Pending { get; private set; }

    public void Reset()
    {
        _window = default;
        _known = false;
        _maximized = false;
        Pending = null;
    }

    /// <summary>True when <paramref name="hwnd"/> is the window the baseline describes.</summary>
    public bool IsBaselineWindow(IntPtr hwnd) => _known && _window.Hwnd == hwnd;
    internal bool IsKnownState(WindowIdentity window, bool maximized)
        => _known && _window == window && _maximized == maximized;

    public void Forget(IntPtr hwnd)
    {
        if (_known && _window.Hwnd == hwnd) Reset();
    }

    // Activation/startup samples establish state, never cause a desktop creation.
    public void Seed(AutomaticMaximizeSnapshot sample)
    {
        Reset();
        if (!sample.Eligible) return;
        _window = sample.Window;
        _known = true;
        _maximized = sample.Maximized;
    }

    public void ObserveLocation(AutomaticMaximizeSnapshot sample, bool allow,
        uint eventTime, long now)
    {
        if (!sample.Eligible)
        {
            // An unrelated background event must not erase the foreground baseline.
            Forget(sample.Window.Hwnd);
            return;
        }
        if (!_known || _window != sample.Window)
        {
            Seed(sample);
            return;
        }
        if (_maximized == sample.Maximized) return;
        bool enteredMaximized = !_maximized && sample.Maximized;
        _maximized = sample.Maximized;
        Pending = null;
        // dwmsEventTime is a wrapping 32-bit tick count. Stale observations do
        // update the baseline, but cannot authorize a delayed desktop creation.
        uint age = unchecked((uint)now - eventTime);
        if (enteredMaximized && allow && age <= LifetimeMs)
            Pending = new(sample.Window, now + DelayMs, now + LifetimeMs, eventTime);
    }

    public void MoveSizeEnded(WindowIdentity window, long now)
    {
        if (Pending is { } request && request.Window == window)
            Pending = request with { Due = now };
    }

    public bool TryTake(AutomaticMaximizeSnapshot current, bool allow,
        bool moving, long now, out AutomaticMaximizeRequest accepted)
    {
        accepted = default;
        if (Pending is not { } request) return false;
        if (current.Window != request.Window || !current.Eligible
            || !current.Maximized || !allow || now > request.Expires)
        {
            Pending = null;
            // Require another real transition after rejection, rather than
            // reusing the old normal-state observation.
            if (current.Window == _window) Seed(current);
            return false;
        }
        if (now < request.Due || moving) return false;
        Pending = null;
        accepted = request;
        return true;
    }
}
