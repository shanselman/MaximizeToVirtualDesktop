namespace MaximizeToVirtualDesktop;

internal static class DesktopCleanupPolicy
{
    // Minimized state is deliberately not an input: an ordinary minimized window is
    // still visible (WS_VISIBLE), so !visible already excludes it. A window that is
    // both minimized and hidden is the "minimize to tray" pattern and must count.
    public static bool IsHiddenCandidate(bool exists, bool visible,
        bool cloakKnown, uint cloakFlags, bool desktopConfirmed, bool inputLoopActive)
        => exists && !visible && cloakKnown && cloakFlags == 0
            && desktopConfirmed && !inputLoopActive;

    public static Guid? SelectFallback(IReadOnlyList<Guid> desktops, Guid target,
        Guid preferred, Guid current)
    {
        if (preferred != target && desktops.Contains(preferred)) return preferred;
        if (current != target && desktops.Contains(current)) return current;
        int index = -1;
        for (int i = 0; i < desktops.Count; i++)
            if (desktops[i] == target) { index = i; break; }
        if (index > 0) return desktops[index - 1];
        if (index >= 0 && index + 1 < desktops.Count) return desktops[index + 1];
        return null;
    }
}

internal sealed class HiddenWindowPolicy
{
    public const int StableHiddenMs = 750;
    private readonly Dictionary<WindowIdentity, (Guid Desktop, long Since)> _since = new();
    internal bool HasCandidates => _since.Count != 0;

    public bool Observe(WindowIdentity window, Guid desktop, bool candidate, long now)
    {
        if (!candidate)
        {
            _since.Remove(window);
            return false;
        }
        if (!_since.TryGetValue(window, out var previous) || previous.Desktop != desktop)
        {
            _since[window] = (desktop, now);
            return false;
        }
        return now - previous.Since >= StableHiddenMs;
    }

    public void Forget(WindowIdentity window) => _since.Remove(window);

    public void RetainOnly(IEnumerable<WindowIdentity> windows)
    {
        if (_since.Count == 0) return;
        var live = windows.ToHashSet();
        foreach (var key in _since.Keys)
            if (!live.Contains(key)) _since.Remove(key);
    }
}
