# Agent Studio in its own window: no system title bar, like FamiGen Studio (docs/agent-studio.md).
# Runs in Windows PowerShell 5.1, outside Revit, so the window lives while Revit is busy or closed.
# Uses the WebView2 files that pyRevit 7 installs. agent_studio.open_window starts it, reads "ready"
# from stdout and falls back to Edge when it ends first; the reason goes to %APPDATA%\T3LabAI\agent_window.log. The address comes in T3LAB_STUDIO_URL: it holds the token.
param([Parameter(Mandatory=$true)][string]$Core, [Parameter(Mandatory=$true)][string]$Loader, [string]$Logo = '')
$ErrorActionPreference = 'Stop'
try {
    $script:asm = [Reflection.Assembly]::LoadFrom($Core)
    [AppDomain]::CurrentDomain.add_AssemblyResolve([ResolveEventHandler]{ param($s, $e)
        if ($e.Name -like 'Microsoft.Web.WebView2.Core,*') { return $script:asm } })
    # C# 5: the compiler of Windows PowerShell knows nothing newer.
    # -IgnoreWarnings: without it Add-Type takes a warning of that compiler for an error.
    Add-Type -IgnoreWarnings -ReferencedAssemblies $Core, System.Windows.Forms, System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

public class T3StudioWindow : Form {
    const int Edge = 5;                 // a strip of the form round the page: the resize border
    readonly string url, data;
    CoreWebView2Controller page;
    public int Code = 3;

    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int a, ref int v, int size);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] static extern int SetCurrentProcessExplicitAppUserModelID(string id);

    T3StudioWindow(string url, string data, string logo) {
        this.url = url; this.data = data;
        Text = "Agent Studio";
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.CenterScreen;
        BackColor = Color.FromArgb(250, 250, 250)      /* T3.Canvas */;
        float k; using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        Rectangle area = Screen.PrimaryScreen.WorkingArea;
        Size = new Size(Math.Min((int)(1320 * k), area.Width), Math.Min((int)(860 * k), area.Height));
        MinimumSize = new Size((int)(520 * k), (int)(420 * k));
        try { if (File.Exists(logo)) using (Bitmap b = new Bitmap(logo)) using (Bitmap s = new Bitmap(b, 64, 64)) Icon = Icon.FromHandle(s.GetHicon()); } catch (Exception) { }
    }

    protected override CreateParams CreateParams {
        get { CreateParams p = base.CreateParams; p.Style |= 0x00040000 | 0x00020000 | 0x00010000 | 0x00080000; return p; }   // size, min, max, system menu: snap and Win+arrows work
    }

    protected override void OnHandleCreated(EventArgs e) {
        base.OnHandleCreated(e);
        int round = 2;
        try { DwmSetWindowAttribute(Handle, 33, ref round, 4); } catch (Exception) { }         // Windows 11; Windows 10 keeps square corners
    }

    // T3.Canvas and T3.BorderStrong, light or dark: the page says which (night in the office).
    void Shade(bool dark) {
        BackColor = dark ? Color.FromArgb(10, 10, 10) : Color.FromArgb(250, 250, 250);
        if (page != null) page.DefaultBackgroundColor = BackColor;
        int frame = dark ? 0x003B3B3B : 0x00D6D6D6;
        try { DwmSetWindowAttribute(Handle, 34, ref frame, 4); } catch (Exception) { }
    }

    protected override async void OnLoad(EventArgs e) {
        base.OnLoad(e);
        try {
            CoreWebView2Environment env = await CoreWebView2Environment.CreateAsync(null, data, null);
            page = await env.CreateCoreWebView2ControllerAsync(Handle);
            Shade(false);
            Fit();
            CoreWebView2 web = page.CoreWebView2;
            web.Settings.AreDevToolsEnabled = false;
            web.Settings.AreDefaultContextMenusEnabled = false;
            web.Settings.IsStatusBarEnabled = false;
            web.Settings.IsZoomControlEnabled = false;
            string home = new Uri(url).GetLeftPart(UriPartial.Authority) + "/";
            web.NavigationStarting += delegate(object s, CoreWebView2NavigationStartingEventArgs a) { if (!a.Uri.StartsWith(home, StringComparison.OrdinalIgnoreCase)) a.Cancel = true; };
            web.NewWindowRequested += delegate(object s, CoreWebView2NewWindowRequestedEventArgs a) { a.Handled = true; };
            web.WebMessageReceived += delegate(object s, CoreWebView2WebMessageReceivedEventArgs a) {
                string m = a.TryGetWebMessageAsString();
                BeginInvoke((MethodInvoker)delegate { Do(m); });         // a move runs its own message loop: not inside the event
            };
            web.NavigationCompleted += delegate(object s, CoreWebView2NavigationCompletedEventArgs a) {
                if (Code == 0) return;
                if (!a.IsSuccess) { Close(); return; }
                Code = 0;
                try { Console.Out.WriteLine("ready"); Console.Out.Flush(); } catch (IOException) { }
                Tell(); page.MoveFocus(CoreWebView2MoveFocusReason.Programmatic);
            };
            web.Navigate(url);
        } catch (Exception ex) {
            Console.Error.WriteLine(ex.Message);
            Close();
        }
    }

    void Do(string m) {
        if (m == "close") Close();
        else if (m == "dark" || m == "light") Shade(m == "dark");
        else if (m == "min") WindowState = FormWindowState.Minimized;
        else if (m == "max") WindowState = WindowState == FormWindowState.Maximized ? FormWindowState.Normal : FormWindowState.Maximized;
        else if (m == "drag") { ReleaseCapture(); SendMessage(Handle, 0x00A1, (IntPtr)2, IntPtr.Zero); }     // WM_NCLBUTTONDOWN, HTCAPTION
    }

    void Tell() {
        if (page != null && Code == 0) page.CoreWebView2.PostWebMessageAsString(WindowState == FormWindowState.Maximized ? "max" : "normal");
    }

    void Fit() {
        if (page == null) return;
        page.IsVisible = WindowState != FormWindowState.Minimized;       // a hidden page draws nothing: the GPU stays with Revit
        int e = WindowState == FormWindowState.Maximized ? 0 : Edge;
        page.Bounds = new Rectangle(e, e, Math.Max(1, ClientSize.Width - 2 * e), Math.Max(1, ClientSize.Height - 2 * e));
    }

    protected override void OnResize(EventArgs e) { base.OnResize(e); Fit(); Tell(); }
    protected override void OnMove(EventArgs e) { base.OnMove(e); if (page != null) page.NotifyParentWindowPositionChanged(); }
    protected override void OnActivated(EventArgs e) { base.OnActivated(e); if (page != null) page.MoveFocus(CoreWebView2MoveFocusReason.Programmatic); }

    [StructLayout(LayoutKind.Sequential)] struct MinMax { public Point reserved, size, position, minTrack, maxTrack; }

    protected override void WndProc(ref Message m) {
        if (m.Msg == 0x0083 && m.WParam != IntPtr.Zero) { m.Result = IntPtr.Zero; return; }     // WM_NCCALCSIZE: the whole window is ours, no system frame
        if (m.Msg == 0x0084 && WindowState == FormWindowState.Normal) {                         // WM_NCHITTEST: the strip resizes
            Point p = PointToClient(new Point(unchecked((int)m.LParam.ToInt64())));
            int x = p.X < Edge * 2 ? 0 : p.X >= ClientSize.Width - Edge * 2 ? 2 : 1, y = p.Y < Edge * 2 ? 0 : p.Y >= ClientSize.Height - Edge * 2 ? 2 : 1;
            m.Result = (IntPtr)new int[,] { { 13, 12, 14 }, { 10, 1, 11 }, { 16, 15, 17 } }[y, x];
            return;
        }
        base.WndProc(ref m);
        if (m.Msg == 0x0024) {                                                                  // WM_GETMINMAXINFO: maximized leaves the taskbar free
            MinMax i = (MinMax)Marshal.PtrToStructure(m.LParam, typeof(MinMax));
            Screen s = Screen.FromHandle(Handle);
            i.position = new Point(s.WorkingArea.X - s.Bounds.X, s.WorkingArea.Y - s.Bounds.Y);
            i.size = new Point(s.WorkingArea.Width, s.WorkingArea.Height);
            Marshal.StructureToPtr(i, m.LParam, false);
        }
    }

    public static int Open(string url, string loader, string logo) {
        SetProcessDPIAware();
        try { SetCurrentProcessExplicitAppUserModelID("T3Lab.AgentStudio"); } catch (Exception) { }
        CoreWebView2Environment.SetLoaderDllFolderPath(loader);
        // One window: a new one closes the one before it, which may show a Studio that has ended.
        using (EventWaitHandle bye = new EventWaitHandle(false, EventResetMode.AutoReset, "Local\\T3LabAgentStudioClose")) {
            using (Mutex one = new Mutex(false, "Local\\T3LabAgentStudio")) {
                bool mine;
                try { mine = one.WaitOne(0); if (!mine) { bye.Set(); mine = one.WaitOne(5000); } } catch (AbandonedMutexException) { mine = true; }
                if (!mine) return 4;
                bye.Reset();
                string data = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "T3LabAI", "WebView2");
                Directory.CreateDirectory(data);
                T3StudioWindow w = new T3StudioWindow(url, data, logo);
                RegisteredWaitHandle wait = ThreadPool.RegisterWaitForSingleObject(bye, delegate { try { w.BeginInvoke((MethodInvoker)w.Close); } catch (Exception) { } }, null, -1, true);
                Application.EnableVisualStyles();
                Application.Run(w);
                wait.Unregister(null);
                if (w.page != null) w.page.Close();
                one.ReleaseMutex();
                return w.Code;
            }
        }
    }
}
'@
    exit [T3StudioWindow]::Open($env:T3LAB_STUDIO_URL, $Loader, $Logo)
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 2
}
