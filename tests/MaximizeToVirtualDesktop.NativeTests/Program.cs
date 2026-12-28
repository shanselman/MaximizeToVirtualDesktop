using System.Diagnostics;
using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;

Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
using var owner = new Form { FormBorderStyle = FormBorderStyle.None };
if (NativeMethods.TryGetSnapBounds(0, out _) || !NativeMethods.TryGetSnapBounds(owner.Handle, out var frame)
    || frame != owner.Bounds)
    throw new InvalidOperationException("Unexpected physical frame for a borderless window.");
if (NativeMethods.IsWindowArranged(owner.Handle) || NativeMethods.FindSnapLayout(owner.Handle, 6).Length != 0)
    throw new InvalidOperationException("A new hidden window qualified for a snap layout.");
Console.WriteLine("PASS: native DWM bounds match the borderless frame and a hidden anchor is rejected.");

var taskbar = NativeMethods.FindWindow("Shell_TrayWnd", null);
if (taskbar != 0)
{
    if (NativeMethods.ClassifySnapFrame(taskbar, frame, true) != null ||
        NativeMethods.ClassifySnapFrame(owner.Handle, frame, true) is not { Hwnd: 0 })
        throw new InvalidOperationException("Exclude the taskbar but retain other occluders.");
    Console.WriteLine("PASS: an overlapping taskbar is ignored while a non-tile window blocks the layout.");
}

var popup = new NativeWindow();
var child = new NativeWindow();
try
{
    popup.CreateHandle(new CreateParams { Parent = owner.Handle, Style = unchecked((int)0x80000000) }); // WS_POPUP
    child.CreateHandle(new CreateParams { Parent = popup.Handle, Style = 0x40000000 }); // WS_CHILD
    if (NativeMethods.GetWindow(popup.Handle, NativeMethods.GW_OWNER) != owner.Handle
        || NativeMethods.RootWindow(child.Handle) != popup.Handle
        || NativeMethods.RootWindow(popup.Handle) != popup.Handle)
        throw new InvalidOperationException("Owned popup clicks must not target the owner.");
    Console.WriteLine("PASS: native child and owned popup resolve to the popup.");
}
finally
{
    child.DestroyHandle();
    popup.DestroyHandle();
}

// ShellExecute gives cmd its own hidden console. Some terminal hosts don't expose one.
using var cmd = Process.Start(new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "cmd.exe"))
{
    Arguments = @"/d /c %SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe -NoProfile -NonInteractive -Command Start-Sleep -Seconds 2",
    UseShellExecute = true,
    WindowStyle = ProcessWindowStyle.Hidden,
}) ?? throw new InvalidOperationException("Unable to start the console probe.");
WindowIdentity console = default;
while (!cmd.WaitForExit(50) && !console.IsValid)
{
    NativeMethods.EnumWindows((hwnd, _) =>
    {
        var window = NativeMethods.ReadWindowIdentity(hwnd);
        if (window.ProcessId != cmd.Id || !NativeMethods.IsClassicConsole(hwnd)) return true;
        console = window;
        return false;
    }, IntPtr.Zero);
}
if (console.IsValid)
{
    if (!NativeMethods.MatchesWindow(console) || NativeMethods.IsMoveSizeActive(console))
        throw new InvalidOperationException("An idle console client blocked desktop operations.");
    Console.WriteLine("PASS: idle native console does not block desktop operations.");
}
else Console.WriteLine("SKIP: no classic console window was exposed by this terminal host.");
cmd.WaitForExit();
