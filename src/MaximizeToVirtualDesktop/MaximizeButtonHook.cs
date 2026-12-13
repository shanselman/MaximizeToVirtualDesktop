using System.Diagnostics;
using System.Runtime.InteropServices;
using MaximizeToVirtualDesktop.Interop;

namespace MaximizeToVirtualDesktop;

/// <summary>
/// Low-level mouse hook that detects Shift+Click on a window's maximize button.
/// Works wherever Windows 11 Snap Layouts works (apps that return HTMAXBUTTON from WM_NCHITTEST).
/// </summary>
/// <remarks>
/// The hook runs on a dedicated thread with its own message loop. Windows delivers every
/// system-wide mouse event to the thread that installed a WH_MOUSE_LL hook and waits for it,
/// so that thread must never block. The UI thread performs synchronous Explorer COM calls
/// (create/switch/remove desktop) and short sleeps; hosting the hook there stalled the
/// whole system's mouse input for as long as those calls took, and repeated timeouts make
/// Windows silently remove the hook.
/// </remarks>
internal sealed class MaximizeButtonHook : IDisposable
{
    private const uint WM_QUIT = 0x0012;
    private const uint PM_NOREMOVE = 0x0000;

    private readonly FullScreenManager _manager;
    private readonly Control _syncControl;
    private readonly AppSettings _settings;
    private IntPtr _hookHandle;
    private Thread? _hookThread;
    private volatile uint _hookThreadId;
    private volatile bool _disposed;

    // Must be stored as a field to prevent GC collection
    private readonly NativeMethods.LowLevelHookProc _hookProc;

    public MaximizeButtonHook(FullScreenManager manager, Control syncControl, AppSettings settings)
    {
        _manager = manager;
        _syncControl = syncControl;
        _settings = settings;
        _hookProc = HookCallback;
    }

    public void Install()
    {
        if (_disposed || _hookThread != null) return;

        // Not disposed here: after a timeout the hook thread may still signal it later.
        var ready = new ManualResetEventSlim();
        _hookThread = new Thread(() => HookThreadMain(ready))
        {
            IsBackground = true,
            Name = "MVD mouse hook",
        };
        _hookThread.Start();
        if (!ready.Wait(TimeSpan.FromSeconds(2)))
            Trace.WriteLine("MaximizeButtonHook: Hook thread did not report readiness in time.");
    }

    private void HookThreadMain(ManualResetEventSlim ready)
    {
        try
        {
            _hookThreadId = NativeMethods.GetCurrentThreadId();
            // Create this thread's message queue before Dispose can post WM_QUIT to it.
            PeekMessage(out _, IntPtr.Zero, 0, 0, PM_NOREMOVE);

            _hookHandle = NativeMethods.SetWindowsHookEx(
                NativeMethods.WH_MOUSE_LL,
                _hookProc,
                NativeMethods.GetModuleHandle(null),
                0);
        }
        finally
        {
            ready.Set();
        }

        if (_hookHandle == IntPtr.Zero)
        {
            Trace.WriteLine("MaximizeButtonHook: Failed to install mouse hook.");
            return;
        }
        Trace.WriteLine("MaximizeButtonHook: Installed on dedicated thread.");

        try
        {
            // Low-level hook callbacks are dispatched while this thread waits in GetMessage.
            // The thread owns no windows, so nothing needs translating or dispatching.
            while (!_disposed && GetMessage(out _, IntPtr.Zero, 0, 0) > 0) { }
        }
        finally
        {
            NativeMethods.UnhookWindowsHookEx(_hookHandle);
            _hookHandle = IntPtr.Zero;
            Trace.WriteLine("MaximizeButtonHook: Uninstalled.");
        }
    }

    // Runs on the hook thread. Keep it short and never call into COM or the UI from here.
    private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
    {
        if (!_disposed && nCode >= NativeMethods.HC_ACTION
            && wParam == (IntPtr)NativeMethods.WM_LBUTTONDOWN)
        {
            bool shiftHeld = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;
            // Normal mode:   Shift+Click  → virtual desktop
            // Inverted mode: plain Click  → virtual desktop; Shift+Click → normal maximize
            bool triggerVirtualDesktop = _settings.InvertShiftClick ? !shiftHeld : shiftHeld;
            // A native-maximize intent only matters in inverted mode, where automatic
            // admission would otherwise move a Shift+maximized window. In normal mode a
            // plain click is never an automatic trigger, so skip the hit test entirely:
            // it is a cross-process SendMessageTimeout and must not run on every click.
            bool recordNativeIntent = !triggerVirtualDesktop && _settings.InvertShiftClick;

            if (triggerVirtualDesktop || recordNativeIntent)
            {
                var hookStruct = Marshal.PtrToStructure<NativeMethods.MSLLHOOKSTRUCT>(lParam);
                var hitWindow = NativeMethods.WindowFromPoint(hookStruct.pt);
                if (hitWindow != IntPtr.Zero && IsClickOnMaximizeButton(hitWindow, hookStruct.pt))
                {
                    var hwnd = GetTopLevelWindow(hitWindow);
                    var identity = NativeMethods.ReadWindowIdentity(hwnd);
                    if (identity.IsValid)
                    {
                        if (recordNativeIntent)
                        {
                            var placement = NativeMethods.WINDOWPLACEMENT.Default;
                            if (NativeMethods.GetWindowPlacement(hwnd, ref placement))
                            {
                                // Record before passing the click on: Shift may be released
                                // by the time the application's WinEvents are delivered.
                                // NormalClicks is UI-thread state; this post is queued before
                                // the application even receives the click, so it is processed
                                // ahead of the WinEvents the click produces.
                                bool alreadyMaximized = placement.showCmd == NativeMethods.SW_MAXIMIZE;
                                TryPost(() => _manager.NormalClicks.Remember(identity,
                                    hookStruct.time, alreadyMaximized));
                            }
                        }
                        else if (TryPost(() =>
                        {
                            if (NativeMethods.MatchesWindow(identity))
                                _manager.Toggle(hwnd);
                        }))
                        {
                            return (IntPtr)1; // Suppress only after successfully posting.
                        }
                    }
                }
            }
        }

        return NativeMethods.CallNextHookEx(_hookHandle, nCode, wParam, lParam);
    }

    private bool TryPost(Action action)
    {
        if (_disposed || _syncControl.IsDisposed || !_syncControl.IsHandleCreated) return false;
        try
        {
            _syncControl.BeginInvoke(() => { if (!_disposed) action(); });
            return true;
        }
        catch (InvalidOperationException)
        {
            // A closing control must not swallow an unhandled click.
            return false;
        }
    }

    private static bool IsClickOnMaximizeButton(IntPtr hwnd, NativeMethods.POINT pt)
    {
        try
        {
            // Use SendMessageTimeout to avoid blocking if the target window is hung.
            // A hung window would cause Windows to silently remove our LL hook.
            IntPtr lParam = (IntPtr)((pt.Y << 16) | (pt.X & 0xFFFF));
            IntPtr result = NativeMethods.SendMessageTimeout(
                hwnd, NativeMethods.WM_NCHITTEST, IntPtr.Zero, lParam,
                NativeMethods.SMTO_ABORTIFHUNG, 100, out IntPtr hitResult);
            return result != IntPtr.Zero && hitResult == (IntPtr)NativeMethods.HTMAXBUTTON;
        }
        catch
        {
            return false;
        }
    }

    private static IntPtr GetTopLevelWindow(IntPtr hwnd)
    {
        // Walk up the parent chain to find the top-level window
        IntPtr current = hwnd;
        IntPtr parent;
        while ((parent = GetParent(current)) != IntPtr.Zero)
        {
            current = parent;
        }
        return current;
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetParent(IntPtr hWnd);

    [StructLayout(LayoutKind.Sequential)]
    private struct MSG
    {
        public IntPtr hwnd;
        public uint message;
        public IntPtr wParam;
        public IntPtr lParam;
        public uint time;
        public NativeMethods.POINT pt;
        public uint lPrivate;
    }

    [DllImport("user32.dll")]
    private static extern int GetMessage(out MSG msg, IntPtr hwnd, uint filterMin, uint filterMax);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PeekMessage(out MSG msg, IntPtr hwnd, uint filterMin, uint filterMax, uint remove);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostThreadMessage(uint threadId, uint msg, IntPtr wParam, IntPtr lParam);

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        var thread = _hookThread;
        if (thread == null) return;
        uint threadId = _hookThreadId;
        if (threadId != 0) PostThreadMessage(threadId, WM_QUIT, IntPtr.Zero, IntPtr.Zero);
        if (!thread.Join(TimeSpan.FromSeconds(2)))
            Trace.WriteLine("MaximizeButtonHook: Hook thread did not exit in time.");
        _hookThread = null;
    }
}
