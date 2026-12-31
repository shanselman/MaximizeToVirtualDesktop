using System.Diagnostics;
using MaximizeToVirtualDesktop;
using MaximizeToVirtualDesktop.Interop;

using var owner = new Form();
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

// Probe only our own hidden window. Reading the transition flag is optional.
if (NativeMethods.GetTransitionsDisabled(owner.Handle) == false
    && NativeMethods.SetTransitionsDisabled(owner.Handle, true))
{
    try
    {
        if (NativeMethods.GetTransitionsDisabled(owner.Handle) != true)
            throw new InvalidOperationException("DWM transition suppression did not take effect.");
    }
    finally
    {
        if (!NativeMethods.SetTransitionsDisabled(owner.Handle, false))
            throw new InvalidOperationException("Could not restore the window's DWM transition policy.");
    }
    if (NativeMethods.GetTransitionsDisabled(owner.Handle) != false)
        throw new InvalidOperationException("DWM transition policy changed after restoration.");
    Console.WriteLine("PASS: window transition policy round-trip.");
}
else Console.WriteLine("SKIP: no readable, enabled and writable DWM transitions on the test window.");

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
