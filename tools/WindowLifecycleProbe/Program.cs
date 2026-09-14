using System.Runtime.InteropServices;

namespace WindowLifecycleProbe;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new ProbeForm());
    }
}

internal sealed class ProbeForm : Form
{
    private readonly CheckBox _hideOnClose = new()
    { Text = "X hides to tray without destroying this HWND", Checked = true, AutoSize = true };
    private readonly Label _status = new() { AutoSize = true, MaximumSize = new Size(670, 0) };
    private readonly System.Windows.Forms.Timer _reshow = new();
    private readonly System.Windows.Forms.Timer _statusTimer = new() { Interval = 500 };
    private readonly NotifyIcon _tray;
    private readonly ContextMenuStrip _trayMenu;
    private readonly StreamWriter _log;
    private bool _quit, _closed;
    private string _lastState = "";

    public ProbeForm()
    {
        Text = "MVD Window Lifecycle Probe";
        Size = new Size(740, 360);
        var logPath = Path.Combine(Path.GetTempPath(),
            $"MVD-WindowLifecycleProbe-{Environment.ProcessId}-{DateTime.UtcNow:yyyyMMdd-HHmmss}.log");
        _log = new StreamWriter(logPath) { AutoFlush = true };
        var panel = new FlowLayoutPanel
        { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, Padding = new Padding(16) };
        panel.Controls.Add(new Label
        {
            AutoSize = true, MaximumSize = new Size(670, 0),
            Text = "This probe does NOT create or delete virtual desktops. Run MVD separately in a disposable Windows session. Use its normal caption maximize button."
        });
        panel.Controls.Add(_hideOnClose);
        var shortHide = new Button { Text = "Hide for 200 ms", AutoSize = true };
        shortHide.Click += (_, _) => TemporaryHide(200);
        panel.Controls.Add(shortHide);
        var longHide = new Button { Text = "Hide for 3 seconds", AutoSize = true };
        longHide.Click += (_, _) => TemporaryHide(3000);
        panel.Controls.Add(longHide);
        var minimize = new Button { Text = "Minimize", AutoSize = true };
        minimize.Click += (_, _) => WindowState = FormWindowState.Minimized;
        panel.Controls.Add(minimize);
        panel.Controls.Add(_status);
        panel.Controls.Add(new Label { Text = $"Log: {logPath}", AutoSize = true, MaximumSize = new Size(670, 0) });
        Controls.Add(panel);

        _trayMenu = new ContextMenuStrip();
        _trayMenu.Items.Add("Show same HWND", null, (_, _) => ShowAgain());
        _trayMenu.Items.Add("Quit (destroy HWND)", null, (_, _) => { _quit = true; Close(); });
        _tray = new NotifyIcon
        { Icon = SystemIcons.Application, Text = "MVD Window Lifecycle Probe", Visible = true, ContextMenuStrip = _trayMenu };
        _tray.DoubleClick += (_, _) => ShowAgain();
        _reshow.Tick += (_, _) => { _reshow.Stop(); ShowAgain(); };
        _statusTimer.Tick += (_, _) => LogState("poll");
        Shown += (_, _) => { LogState("shown"); _statusTimer.Start(); };
        VisibleChanged += (_, _) => LogState("visible-changed");
        Resize += (_, _) => LogState("resize");
    }

    private void TemporaryHide(int milliseconds)
    {
        LogState($"temporary-hide-{milliseconds}");
        _reshow.Stop(); _reshow.Interval = milliseconds;
        Hide(); _reshow.Start();
    }

    private void ShowAgain()
    {
        Show();
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        Activate();
        LogState("show-same-hwnd");
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        LogState($"closing-{e.CloseReason}");
        if (!_quit && e.CloseReason == CloseReason.UserClosing && _hideOnClose.Checked)
        {
            e.Cancel = true;
            _reshow.Stop();
            Hide();
        }
        base.OnFormClosing(e);
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        LogState("closed"); _closed = true;
        _statusTimer.Stop(); _statusTimer.Dispose();
        _reshow.Stop(); _reshow.Dispose();
        _tray.Visible = false; _tray.Dispose(); _trayMenu.Dispose();
        _log.Dispose();
        base.OnFormClosed(e);
    }

    private void LogState(string cause)
    {
        if (_closed || !IsHandleCreated) return;
        uint thread = GetWindowThreadProcessId(Handle, out uint process);
        int hr = DwmGetWindowAttribute(Handle, 14, out uint cloak, sizeof(uint));
        string state = $"hwnd=0x{Handle.ToInt64():X} pid={process} tid={thread} "
            + $"visible={IsWindowVisible(Handle)} iconic={IsIconic(Handle)} "
            + $"cloak={(hr >= 0 ? cloak.ToString() : $"unknown:0x{hr:X8}")} state={WindowState}";
        _status.Text = state;
        if (cause != "poll" || state != _lastState)
            _log.WriteLine($"{DateTime.UtcNow:O}\t{cause}\t{state}");
        _lastState = state;
    }

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint process);
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsIconic(IntPtr hwnd);
    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(IntPtr hwnd, uint attribute, out uint value, uint size);
}
