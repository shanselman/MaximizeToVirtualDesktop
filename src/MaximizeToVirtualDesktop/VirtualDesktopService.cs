using System.Diagnostics;
using System.Runtime.InteropServices;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

/// <summary>
/// Wraps the COM virtual desktop APIs. All methods are defensive — they catch COM
/// exceptions and return success/failure rather than throwing.
/// </summary>
internal sealed class VirtualDesktopService : IDisposable
{
    private DesktopManagerAdapter? _managerInternal;
    private IVirtualDesktopManager? _manager;
    private IApplicationViewCollection? _viewCollection;
    private IVirtualDesktopPinnedApps? _pinnedApps;
    private int _buildNumber;
    private bool _disposed;
    private readonly Dictionary<string, (int Error, Guid? Target, long Next, int Skipped)> _failures = new();

    public bool IsInitialized => _managerInternal != null && _manager != null;

    // A hidden window can fail the same query on every scan. Trace.AutoFlush
    // otherwise turns each failure into a synchronous write on the UI thread.
    private void LogFailure(string operation, Exception error, Guid? target = null)
    {
        long now = Environment.TickCount64;
        if (_failures.TryGetValue(operation, out var last)
            && last.Error == error.HResult && last.Target == target && now < last.Next)
        {
            _failures[operation] = (last.Error, target, last.Next, last.Skipped + 1);
            return;
        }
        _failures[operation] = (error.HResult, target, now + 30_000, 0);
        string subject = target.HasValue ? $" for {target}" : "";
        string repeats = last.Skipped == 0 ? "" : $" ({last.Skipped} repeated failures suppressed)";
        Trace.WriteLine($"VirtualDesktopService: {operation} failed{subject}: {error.GetType().Name} "
            + $"(0x{error.HResult:X8}): {error.Message}{repeats}");
    }

    public bool Initialize(int windowsBuildNumber)
    {
        _buildNumber = windowsBuildNumber;
        IServiceProvider10? shell = null;
        try
        {
            shell = (IServiceProvider10)Activator.CreateInstance(
                Type.GetTypeFromCLSID(ComGuids.CLSID_ImmersiveShell)!)!;

            var mgrInternalGuid = ComGuids.IID_VirtualDesktopManagerInternal;
            var mgrInternalRaw = shell.QueryService(
                ref Unsafe.AsRef(ComGuids.CLSID_VirtualDesktopManagerInternal), ref mgrInternalGuid);

            _managerInternal = DesktopManagerAdapter.Create(mgrInternalRaw, windowsBuildNumber);

            _manager = (IVirtualDesktopManager)Activator.CreateInstance(
                Type.GetTypeFromCLSID(ComGuids.CLSID_VirtualDesktopManager)!)!;

            var viewCollGuid = typeof(IApplicationViewCollection).GUID;
            _viewCollection = (IApplicationViewCollection)shell.QueryService(
                ref viewCollGuid, ref viewCollGuid);

            ConnectPinService(shell);

            Trace.WriteLine("VirtualDesktopService: COM initialized successfully.");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: COM initialization failed: {ex.Message}");
            ReleaseComObjects();
            return false;
        }
        finally
        {
            if (shell != null) Marshal.ReleaseComObject(shell);
        }
    }

    /// <summary>
    /// Reinitialize COM objects (e.g. after Explorer restart).
    /// </summary>
    public bool Reinitialize()
    {
        ReleaseComObjects();
        return Initialize(_buildNumber);
    }

    public Guid? GetCurrentDesktopId()
    {
        IVirtualDesktop? desktop = null;
        try { return GetCurrentDesktopId(out desktop); }
        finally
        {
            if (desktop != null) Marshal.ReleaseComObject(desktop);
        }
    }

    // The caller owns the returned COM reference even when GetId fails.
    private Guid? GetCurrentDesktopId(out IVirtualDesktop? desktop)
    {
        desktop = null;
        try
        {
            desktop = _managerInternal?.GetCurrentDesktop();
            return desktop?.GetId();
        }
        catch (Exception ex)
        {
            LogFailure(nameof(GetCurrentDesktopId), ex);
            return null;
        }
    }

    public Guid? GetDesktopIdForWindow(IntPtr hwnd)
    {
        try
        {
            return _manager?.GetWindowDesktopId(hwnd);
        }
        catch (Exception ex)
        {
            LogFailure(nameof(GetDesktopIdForWindow), ex);
            return null;
        }
    }

    /// <summary>
    /// Creates a new virtual desktop. Returns its ID, or null on failure.
    /// </summary>
    public (IVirtualDesktop? desktop, Guid? id) CreateDesktop()
    {
        try
        {
            var desktop = _managerInternal!.CreateDesktop();
            var id = desktop.GetId();
            Trace.WriteLine($"VirtualDesktopService: Created desktop {id}");
            return (desktop, id);
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: CreateDesktop failed: {ex.Message}");
            return (null, null);
        }
    }

    /// <summary>
    /// Moves a window to the specified desktop. Uses MoveViewToDesktop for cross-process windows.
    /// </summary>
    public bool MoveWindowToDesktop(IntPtr hwnd, IVirtualDesktop desktop)
    {
        IApplicationView? view = null;
        try
        {
            // For cross-process windows, we must use the view-based approach
            _viewCollection?.GetViewForHwnd(hwnd, out view);

            if (view != null)
            {
                _managerInternal!.MoveViewToDesktop(view, desktop);
            }
            else
            {
                // Fallback to the documented API (only works for own-process windows
                // or when the other approach fails)
                var desktopId = desktop.GetId();
                _manager!.MoveWindowToDesktop(hwnd, ref desktopId);
            }

            Trace.WriteLine($"VirtualDesktopService: Moved window {hwnd}");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: MoveWindowToDesktop failed for hwnd={hwnd}: {ex.GetType().Name}: {ex.Message}");
            // Never move a different HWND and report success for the requested one.
            return false;
        }
        finally
        {
            if (view != null) Marshal.ReleaseComObject(view);
        }
    }

    public bool SwitchToDesktop(IVirtualDesktop desktop, bool animate)
    {
        try
        {
            // Do not join our input queue to Explorer or the foreground application.
            // A cosmetic focus workaround must not couple their responsiveness to ours.
            if (animate)
                _managerInternal!.SwitchDesktopWithAnimation(desktop);
            else
                _managerInternal!.SwitchDesktop(desktop);

            Trace.WriteLine("VirtualDesktopService: Switched desktop");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: SwitchToDesktop failed: {ex.Message}");
            return false;
        }
    }

    /// <summary>
    /// Removes a virtual desktop. Windows on it move to the fallback desktop.
    /// </summary>
    public bool RemoveDesktop(IVirtualDesktop desktop)
    {
        IVirtualDesktop? current = null;
        IVirtualDesktop? adjacent = null;
        try
        {
            // Find a fallback desktop (the current one, or adjacent)
            current = _managerInternal!.GetCurrentDesktop();
            IVirtualDesktop fallback;

            var targetId = desktop.GetId();
            if (current.GetId() == targetId)
            {
                // We're removing the current desktop — find an adjacent one
                int hr = _managerInternal.GetAdjacentDesktop(desktop, 3, out fallback); // 3 = Left
                if (hr != 0)
                {
                    hr = _managerInternal.GetAdjacentDesktop(desktop, 4, out fallback); // 4 = Right
                    if (hr != 0)
                    {
                        Trace.WriteLine("VirtualDesktopService: No adjacent desktop for fallback, cannot remove.");
                        return false;
                    }
                }
                adjacent = fallback;
            }
            else
            {
                fallback = current;
            }

            _managerInternal!.RemoveDesktop(desktop, fallback);
            Trace.WriteLine($"VirtualDesktopService: Removed desktop {targetId}");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: RemoveDesktop failed: {ex.Message}");
            return false;
        }
        finally
        {
            if (adjacent != null) Marshal.ReleaseComObject(adjacent);
            if (current != null) Marshal.ReleaseComObject(current);
        }
    }

    public bool TryGetDesktopIds(out IReadOnlyList<Guid> ids)
    {
        ids = Array.Empty<Guid>();
        IObjectArray? desktops = null;
        try
        {
            _managerInternal!.GetDesktops(out desktops);
            desktops.GetCount(out int count);
            var result = new List<Guid>(count);
            var iid = typeof(IVirtualDesktop).GUID;
            for (int i = 0; i < count; i++)
            {
                desktops.GetAt(i, ref iid, out object item);
                try { result.Add(((IVirtualDesktop)item).GetId()); }
                finally { Marshal.ReleaseComObject(item); }
            }
            if (result.Count == 0) return false;
            ids = result;
            return true;
        }
        catch (Exception ex)
        {
            LogFailure(nameof(TryGetDesktopIds), ex);
            return false;
        }
        finally
        {
            if (desktops != null) Marshal.ReleaseComObject(desktops);
        }
    }

    /// <summary>
    /// Remove an owned desktop using freshly resolved IDs and an explicit fallback.
    /// A failed enumeration is not evidence that the desktop has been deleted.
    /// </summary>
    public bool RemoveDesktop(Guid desktopId, Guid preferredFallbackId, out Guid? currentBefore,
        Func<bool>? canRemove = null, Func<IVirtualDesktop, bool>? switchBack = null)
    {
        currentBefore = null;
        var manager = _managerInternal;
        if (manager == null) return false;
        IVirtualDesktop? current = null;
        IVirtualDesktop? targetLookup = null;
        IVirtualDesktop? fallbackLookup = null;
        try
        {
            if (GetCurrentDesktopId(out current) is not { } currentId)
                return TryGetDesktopIds(out var remaining) && !remaining.Contains(desktopId);

            // Usually the current desktop is either the target or the fallback.
            // Borrow it in that role and track only separately acquired COM refs.
            IVirtualDesktop? Resolve(Guid id, out IVirtualDesktop? lookup)
            {
                lookup = null;
                if (id == currentId) return current;
                lookup = FindDesktop(id);
                return lookup;
            }

            var desktop = Resolve(desktopId, out targetLookup);
            var selectedId = preferredFallbackId;
            IVirtualDesktop? fallback = null;
            if (desktop != null && selectedId != desktopId)
                fallback = Resolve(selectedId, out fallbackLookup);

            if (desktop == null || fallback == null)
            {
                // A failed lookup can be transient. Only a complete enumeration
                // can retire an absent target or select an alternative fallback.
                if (!TryGetDesktopIds(out var ids)) return false;
                if (!ids.Contains(desktopId)) return true;
                var id = DesktopCleanupPolicy.SelectFallback(ids, desktopId,
                    preferredFallbackId, currentId);
                if (id == null) return false;
                selectedId = id.Value;
                desktop ??= Resolve(desktopId, out targetLookup);
                fallback = Resolve(selectedId, out fallbackLookup);
            }

            if (selectedId == desktopId || desktop == null || fallback == null
                || (targetLookup != null && targetLookup.GetId() != desktopId)
                || (fallbackLookup != null && fallbackLookup.GetId() != selectedId)) return false;

            // Shell migrates this desktop's views to the fallback. A hidden tray
            // window need not expose a movable IApplicationView to our process.
            // COM calls above may have pumped messages, invalidating this decision.
            if (switchBack != null && currentId == desktopId)
            {
                // Lookup may have pumped a user switch. Never switch away from another desktop.
                if (GetCurrentDesktopId() != desktopId || !ReferenceEquals(_managerInternal, manager)
                    || (canRemove != null && !canRemove()) || !switchBack(fallback)) return false;
            }
            if (!ReferenceEquals(_managerInternal, manager) || (canRemove != null && !canRemove())) return false;
            currentBefore = currentId;
            manager.RemoveDesktop(desktop, fallback);
            Trace.WriteLine($"VirtualDesktopService: Removed {desktopId}; fallback={selectedId}");
            return true;
        }
        catch (Exception ex)
        {
            LogFailure("Cleanup", ex, desktopId);
            return false;
        }
        finally
        {
            if (fallbackLookup != null) Marshal.ReleaseComObject(fallbackLookup);
            if (targetLookup != null) Marshal.ReleaseComObject(targetLookup);
            if (current != null) Marshal.ReleaseComObject(current);
        }
    }

    public bool SetDesktopName(IVirtualDesktop desktop, string name)
    {
        IntPtr hstring = IntPtr.Zero;
        try
        {
            int hr = NativeMethods.WindowsCreateString(name, name.Length, out hstring);
            if (hr != 0) return false;

            _managerInternal!.SetDesktopName(desktop, hstring);
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: SetDesktopName failed: {ex.Message}");
            return false;
        }
        finally
        {
            if (hstring != IntPtr.Zero) NativeMethods.WindowsDeleteString(hstring);
        }
    }

    public IVirtualDesktop? FindDesktop(Guid desktopId)
    {
        try
        {
            return _managerInternal?.FindDesktop(ref desktopId);
        }
        catch (Exception ex)
        {
            LogFailure(nameof(FindDesktop), ex);
            return null;
        }
    }

    private bool ConnectPinService(IServiceProvider10 shell)
    {
        try
        {
            var pinnedGuid = typeof(IVirtualDesktopPinnedApps).GUID;
            var service = (IVirtualDesktopPinnedApps)shell.QueryService(
                ref Unsafe.AsRef(ComGuids.CLSID_VirtualDesktopPinnedApps), ref pinnedGuid);
            if (_pinnedApps != null) Marshal.ReleaseComObject(_pinnedApps);
            _pinnedApps = service;
            return service != null;
        }
        catch (Exception ex)
        {
            LogFailure(nameof(ConnectPinService), ex);
            return false;
        }
    }

    public bool ReconnectPinService()
    {
        if (!IsInitialized) return false;
        IServiceProvider10? shell = null;
        try
        {
            shell = (IServiceProvider10)Activator.CreateInstance(
                Type.GetTypeFromCLSID(ComGuids.CLSID_ImmersiveShell)!)!;
            return ConnectPinService(shell);
        }
        catch (Exception ex)
        {
            LogFailure(nameof(ReconnectPinService), ex);
            return false;
        }
        finally
        {
            if (shell != null) Marshal.ReleaseComObject(shell);
        }
    }

    /// <summary>Null means the Shell could not verify pin state.</summary>
    public bool? IsWindowPinned(IntPtr hwnd, bool includeApp = false)
    {
        IApplicationView? view = null;
        try
        {
            if (_pinnedApps == null || _viewCollection == null) return null;
            _viewCollection.GetViewForHwnd(hwnd, out view);
            if (view == null) return null;
            if (_pinnedApps.IsViewPinned(view)) return true;
            if (!includeApp) return false;
            view.GetAppUserModelId(out var appId);
            return !string.IsNullOrEmpty(appId) && _pinnedApps.IsAppIdPinned(appId);
        }
        catch (Exception ex)
        {
            LogFailure(nameof(IsWindowPinned), ex);
            return null;
        }
        finally
        {
            if (view != null) Marshal.ReleaseComObject(view);
        }
    }

    /// <summary>
    /// Pin a window's view to all virtual desktops.
    /// </summary>
    public bool PinWindow(IntPtr hwnd)
    {
        IApplicationView? view = null;
        try
        {
            if (_pinnedApps == null || _viewCollection == null) return false;
            _viewCollection.GetViewForHwnd(hwnd, out view);
            if (view == null) return false;
            _pinnedApps.PinView(view);
            Trace.WriteLine($"VirtualDesktopService: Pinned window {hwnd}");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: PinWindow failed: {ex.Message}");
            return false;
        }
        finally
        {
            if (view != null) Marshal.ReleaseComObject(view);
        }
    }

    /// <summary>
    /// Unpin a window's view from all virtual desktops.
    /// </summary>
    public bool UnpinWindow(IntPtr hwnd)
    {
        IApplicationView? view = null;
        try
        {
            if (_pinnedApps == null || _viewCollection == null) return false;
            _viewCollection.GetViewForHwnd(hwnd, out view);
            if (view == null) return false;
            _pinnedApps.UnpinView(view);
            Trace.WriteLine($"VirtualDesktopService: Unpinned window {hwnd}");
            return true;
        }
        catch (Exception ex)
        {
            Trace.WriteLine($"VirtualDesktopService: UnpinWindow failed: {ex.Message}");
            return false;
        }
        finally
        {
            if (view != null) Marshal.ReleaseComObject(view);
        }
    }

    private void ReleaseComObjects()
    {
        if (_managerInternal != null) { _managerInternal.Dispose(); _managerInternal = null; }
        if (_manager != null) { Marshal.ReleaseComObject(_manager); _manager = null; }
        if (_viewCollection != null) { Marshal.ReleaseComObject(_viewCollection); _viewCollection = null; }
        if (_pinnedApps != null) { Marshal.ReleaseComObject(_pinnedApps); _pinnedApps = null; }
    }

    public void Dispose()
    {
        if (!_disposed)
        {
            ReleaseComObjects();
            _disposed = true;
        }
    }
}

// Helper to pass readonly Guid fields by ref to COM
internal static class Unsafe
{
    internal static ref Guid AsRef(in Guid guid)
    {
        // We need to pass a readonly static Guid by ref to COM QueryService.
        // This is safe because COM only reads the value.
        unsafe
        {
            fixed (Guid* p = &guid)
            {
                return ref *p;
            }
        }
    }
}
