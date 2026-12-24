using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Win32;

// Without it .NET takes the program for one from before high-resolution screens. The rest of what
// they need is in Window.exe.config and Window.manifest.
[assembly: TargetFramework(".NETFramework,Version=v4.7.2", FrameworkDisplayName = ".NET Framework 4.7.2")]
[assembly: AssemblyTitle("TrioBridge AI")]
[assembly: AssemblyProduct("TrioBridge AI")]
[assembly: AssemblyCompany("TrioBridge AI")]

namespace TrioBridge
{
/// The page in a window of its own. Its worker reaches Office from outside, through Office.exe.
internal sealed class WindowPage : WebPage
{
    readonly Action<string> titled;

    protected override string Place { get { return "窗口"; } }
    protected override string WorkerScript { get { return "window-worker.mjs"; } }
    protected override string DeckTitle { get { return english ? "Save and open in PowerPoint" : "保存并在 PowerPoint 中打开"; } }
    protected override bool Bound { get { return host != null; } }
    protected override string Memory { get { return Path.Combine(DataFolder, "Window"); } }
    protected override bool AsksHowToStart { get { return true; } }
    protected override void TitleChanged(string title)
    {
        if (!string.IsNullOrEmpty(title)) titled(title);
    }
    internal WindowPage(string hostName, Action<string> titleChanged)
    {
        titled = titleChanged;
        host = hostName;
    }
    protected override void OnControlAdded(ControlEventArgs e)
    {
        base.OnControlAdded(e);
        ListenForZoom(e.Control);
    }
    // The page's own shortcuts for zooming are off, with those for printing and reloading.
    [MethodImpl(MethodImplOptions.NoInlining)]
    static void ListenForZoom(Control control)
    {
        var browser = control as WebView2;
        if (browser == null) return;
        browser.KeyDown += (sender, e) => {
            if (e.Modifiers != Keys.Control && e.Modifiers != (Keys.Control | Keys.Shift)) return;
            double zoom = e.KeyCode == Keys.Oemplus || e.KeyCode == Keys.Add ? browser.ZoomFactor * 1.1
                : e.KeyCode == Keys.OemMinus || e.KeyCode == Keys.Subtract ? browser.ZoomFactor / 1.1
                : e.KeyCode == Keys.D0 || e.KeyCode == Keys.NumPad0 ? 1 : 0;
            if (zoom == 0) return;
            browser.ZoomFactor = Math.Max(0.5, Math.Min(3, zoom));
            e.Handled = true;
        };
    }
}

internal sealed class WorkbenchWindow : Form
{
    [DllImport("user32.dll")]
    static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("dwmapi.dll")]
    static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);

    internal WorkbenchWindow(string host)
    {
        AutoScaleDimensions = new SizeF(96, 96);
        AutoScaleMode = AutoScaleMode.Dpi;
        Text = "三桥 AI · 本地工作台";
        ClientSize = new Size(1000, 750);
        MinimumSize = new Size(390, 530);
        StartPosition = FormStartPosition.Manual;
        Icon = Mark();
        Controls.Add(new WindowPage(host, title => Text = title));
    }
    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        // By now it has its size for this screen's resolution. On a small screen it would reach
        // below the taskbar, and the request box is at the bottom.
        Rectangle area = Screen.FromPoint(Cursor.Position).WorkingArea;
        Size = new Size(Math.Min(Width, area.Width), Math.Min(Height, area.Height));
        Location = new Point(area.X + (area.Width - Width) / 2, area.Y + (area.Height - Height) / 2);
    }
    /// The icon in every size, for the title bar and the taskbar at any resolution.
    internal static Icon Mark()
    {
        using (var file = typeof(WorkbenchWindow).Assembly.GetManifestResourceStream("TrioBridge.ico"))
            return new Icon(file);
    }
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        object light = Registry.GetValue(
            @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1);
        int dark = 0.Equals(light) ? 1 : 0;
        // Older versions of Windows don't know it, and keep their light title bar.
        try { DwmSetWindowAttribute(Handle, 20, ref dark, sizeof(int)); }
        catch (DllNotFoundException) { }
    }
    /// In front of the Office app it was asked for from, not behind it.
    internal void BringForward()
    {
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        Show();
        Activate();
        SetForegroundWindow(Handle);
    }
}

/// One program holds every window. A second start, as from the ribbon, asks the first one for its
/// window and ends.
internal sealed class Workbench : ApplicationContext
{
    const string Name = "ai.triobridge.workbench";
    readonly Dictionary<string, WorkbenchWindow> windows = new Dictionary<string, WorkbenchWindow>();
    readonly SynchronizationContext ui;

    [DllImport("user32.dll")]
    static extern bool AllowSetForegroundWindow(int process);

    static string PipeName
    {
        get { return Name + "." + Process.GetCurrentProcess().SessionId; }
    }
    static string Requested(string[] args)
    {
        return new[] { "word", "excel", "powerpoint" }.FirstOrDefault(host => args.Contains("--office=" + host));
    }

    [STAThread]
    static int Main(string[] args)
    {
        string host = Requested(args);
        for (int attempt = 0; attempt < 5; attempt++)
        {
            bool first;
            using (new Mutex(true, @"Local\" + Name, out first))
            {
                if (first) return Run(host);
                if (PassOn(host)) return 0;
            }
            // The first one was closing and has nothing to hand over to any more.
        }
        return 1;
    }
    static int Run(string host)
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
        var workbench = new Workbench();
        if (!workbench.Open(host)) return 0;
        var listener = new Thread(workbench.Listen) { IsBackground = true };
        listener.Start();
        Application.Run(workbench);
        return 0;
    }
    Workbench() { ui = SynchronizationContext.Current; }

    static bool PassOn(string host)
    {
        // Only the program that Windows has just started may give the front away.
        AllowSetForegroundWindow(-1);
        try
        {
            using (var pipe = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut))
            {
                pipe.Connect(3000);
                var request = new byte[] { (byte)(host == null ? '-' : host[0]) };
                pipe.Write(request, 0, 1);
                return pipe.ReadByte() == '+';
            }
        }
        catch (Exception e)
        {
            if (e is TimeoutException || e is IOException) return false;
            throw;
        }
    }
    void Listen()
    {
        while (true)
        {
            try
            {
                using (var pipe = new NamedPipeServerStream(PipeName, PipeDirection.InOut, 1))
                {
                    pipe.WaitForConnection();
                    char asked = (char)pipe.ReadByte();
                    string host = new[] { "word", "excel", "powerpoint" }.FirstOrDefault(name => name[0] == asked);
                    ui.Send(_ => Open(host), null);
                    pipe.WriteByte((byte)'+');
                    pipe.WaitForPipeDrain();
                }
            }
            catch (IOException) { Thread.Sleep(100); }
            // The last window has just closed.
            catch (InvalidAsynchronousStateException) { return; }
        }
    }

    bool Open(string host)
    {
        if (host == null) host = Choose();
        if (host == null) return false;
        WorkbenchWindow window;
        if (!windows.TryGetValue(host, out window))
        {
            window = new WorkbenchWindow(host);
            windows[host] = window;
            window.FormClosed += (sender, e) => {
                windows.Remove(host);
                if (windows.Count == 0) ExitThread();
            };
        }
        window.BringForward();
        return true;
    }

    /// Started by itself, it asks which Office app it is for.
    static string Choose()
    {
        string chosen = null;
        using (var form = new Form {
            Text = "TrioBridge AI", FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false,
            AutoScaleDimensions = new SizeF(96, 96), AutoScaleMode = AutoScaleMode.Dpi, ClientSize = new Size(400, 130),
            StartPosition = FormStartPosition.CenterScreen, Icon = WorkbenchWindow.Mark()
        })
        {
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 60, Padding = new Padding(16, 8, 16, 8) };
            foreach (string name in new[] { "Word", "Excel", "PowerPoint" })
            {
                var button = new Button { Text = name, Width = 114, Height = 34 };
                button.Click += (sender, e) => { chosen = ((Button)sender).Text.ToLowerInvariant(); form.Close(); };
                buttons.Controls.Add(button);
            }
            form.Controls.Add(new Label {
                Dock = DockStyle.Fill, Padding = new Padding(20, 16, 20, 0),
                Text = "选择正在使用的 Office 应用\nChoose the Office app you are using"
            });
            form.Controls.Add(buttons);
            form.ShowDialog();
        }
        return chosen;
    }
}
}
