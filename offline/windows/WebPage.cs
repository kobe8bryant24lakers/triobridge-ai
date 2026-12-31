using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

[assembly: ComVisible(false)]
[assembly: AssemblyVersion("1.0.0.0")]

namespace TrioBridge
{
// The packaged page in a WebView2, with the worker that does its work behind it. The pane inside
// Office (TaskPane.cs) and the separate window (Window.cs) are made from it, so both allow the
// page the same few things.
public abstract class WebPage : UserControl
{
    internal const string PageUrl = "https://triobridge.local/offline.html";
    // Microsoft's own web installer for the WebView2 Runtime, about 2 MB.
    internal const string RuntimeDownload = "https://go.microsoft.com/fwlink/p/?LinkId=2124703";
    // WebView2's own files are in one folder, "pane", for the pane and the window.
    static readonly string Folder = Path.GetDirectoryName(typeof(WebPage).Assembly.Location);
    static readonly string Sdk = Path.GetFileName(Folder) == "pane" ? Folder : Path.Combine(Folder, "pane");
    static readonly string Root = Directory.GetParent(Sdk).FullName;
    static readonly object LoaderLock = new object();
    static bool loaderConfigured;
    readonly int uiThread = Thread.CurrentThread.ManagedThreadId;
    readonly SemaphoreSlim outputLock = new SemaphoreSlim(1, 1);
    readonly HashSet<string> pending = new HashSet<string>();
    readonly Dictionary<string, string> requests = new Dictionary<string, string>();
    TaskCompletionSource<Dictionary<string, object>> starting;
    Control browserControl;
    protected Process worker;
    StreamWriter workerInput;
    int stopped, generation;
    bool initializing, loaded;
    string cache;
    long languageRevision;
    protected string host;
    protected bool english;

    // What tells the pane and the window apart.
    /// The part of the message or button that names it, as in "重新打开侧边栏".
    protected abstract string Place { get; }
    protected abstract string WorkerScript { get; }
    protected abstract string DeckTitle { get; }
    /// Whether what it stands for is still there, so that it may start or show a dialog.
    protected abstract bool Bound { get; }
    protected virtual void CheckOwner() { }
    protected virtual object Native(Dictionary<string, object> request)
    {
        throw new InvalidOperationException("无效的 Office 操作。");
    }
    /// Where the page keeps what it remembers. Without a folder of its own it gets one that is
    /// deleted afterwards.
    protected virtual string Memory { get { return null; } }
    /// Asks the worker how to start; the answer's script runs before the page.
    protected virtual bool AsksHowToStart { get { return false; } }
    protected virtual void TitleChanged(string title) { }

    static WebPage()
    {
        // Office and the window's program look for assemblies in their own folders. Resolve only
        // the two SDK assemblies shipped with this package.
        AppDomain.CurrentDomain.AssemblyResolve += ResolveWebViewAssembly;
    }
    static Assembly ResolveWebViewAssembly(object sender, ResolveEventArgs args)
    {
        string name = new AssemblyName(args.Name).Name;
        if (name != "Microsoft.Web.WebView2.Core" && name != "Microsoft.Web.WebView2.WinForms")
            return null;
        string file = Path.Combine(Sdk, name + ".dll");
        return File.Exists(file) ? Assembly.LoadFrom(file) : null;
    }
    protected WebPage()
    {
        BackColor = Color.White;
        Dock = DockStyle.Fill;
        SetStatus("正在打开三桥 AI…");
    }
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        StartWhenReady();
    }
    protected bool Stopped { get { return stopped != 0; } }
    protected void StartWhenReady()
    {
        if (!Bound || initializing || stopped != 0 || !IsHandleCreated) return;
        initializing = true;
        int session = generation;
        BeginInvoke(new Action(() => {
            try { Initialize(session); }
            catch (Exception) { Fail("三桥 AI 的组件缺失，请关闭 Office 后重新运行安装程序。"); }
        }));
    }
    protected void RequireUiThread()
    {
        if (Thread.CurrentThread.ManagedThreadId != uiThread ||
            Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
            throw new InvalidOperationException("请从 Office 窗口打开侧边栏。");
    }
    internal static bool ValidHost(string value)
    {
        return value == "word" || value == "excel" || value == "powerpoint";
    }
    internal static bool TrustedPage(string value)
    {
        if (value == null) return false;
        int hash = value.IndexOf('#');
        return (hash < 0 ? value : value.Substring(0, hash)) == PageUrl;
    }
    internal static bool LocalResource(string value)
    {
        Uri uri;
        return Uri.TryCreate(value, UriKind.Absolute, out uri) &&
               uri.Scheme == "https" && uri.Host == "triobridge.local" &&
               uri.IsDefaultPort && uri.UserInfo.Length == 0;
    }
    internal static bool LocalBlob(string value)
    {
        return value != null && value.StartsWith("blob:https://triobridge.local/", StringComparison.Ordinal);
    }
    [StructLayout(LayoutKind.Sequential)]
    struct SystemInfo
    {
        public ushort ProcessorArchitecture, Reserved;
        public uint PageSize;
        public IntPtr MinimumApplicationAddress, MaximumApplicationAddress, ActiveProcessorMask;
        public uint NumberOfProcessors, ProcessorType, AllocationGranularity;
        public ushort ProcessorLevel, ProcessorRevision;
    }
    [DllImport("kernel32.dll")]
    static extern void GetSystemInfo(out SystemInfo info);
    internal static string ProcessArchitecture()
    {
        // Match the WebView2 SDK's process architecture detection. An x64 client
        // running on Windows on Arm requires the x64 loader, including ARM64EC Office.
        SystemInfo info;
        GetSystemInfo(out info);
        switch (info.ProcessorArchitecture)
        {
            case 0: return "x86";
            case 9: return "x64";
            case 12: return "arm64";
            default: throw new InvalidOperationException("不支持当前 Office 进程架构。");
        }
    }
    [MethodImpl(MethodImplOptions.NoInlining)]
    async void Initialize(int session)
    {
        try
        {
            RequireUiThread();
            if (stopped != 0 || session != generation) return;
            string ui = Path.Combine(Root, "resources", "app", "ui");
            if (!File.Exists(Path.Combine(ui, "offline.html")))
                throw new InvalidOperationException("三桥 AI 的文件缺失，请重新解压安装包并运行安装程序。");
            lock (LoaderLock)
            {
                if (!loaderConfigured)
                {
                    string loader = Path.Combine(Sdk, "runtimes", "win-" + ProcessArchitecture(), "native");
                    if (!File.Exists(Path.Combine(loader, "WebView2Loader.dll")))
                        throw new InvalidOperationException("三桥 AI 的组件缺失，请重新解压安装包并运行安装程序。");
                    try { CoreWebView2Environment.SetLoaderDllFolderPath(loader); }
                    catch (InvalidOperationException)
                    {
                        // Another control in this Office process may already have
                        // initialized the same SDK's loader. Verify that it works.
                        CoreWebView2Environment.GetAvailableBrowserVersionString();
                    }
                    loaderConfigured = true;
                }
            }
            string memory = Memory;
            if (memory == null)
                // A separate profile avoids cross-window permission/session sharing.
                memory = cache = Path.Combine(DataFolder, "PaneCache", Guid.NewGuid().ToString("N"));
            var environment = await CoreWebView2Environment.CreateAsync(null, memory);
            if (stopped != 0 || session != generation) return;
            var browser = new WebView2 { Dock = DockStyle.Fill, AllowExternalDrop = false };
            browserControl = browser;
            foreach (Control child in new List<Control>(ControlItems())) child.Dispose();
            Controls.Add(browser);
            await browser.EnsureCoreWebView2Async(environment);
            if (stopped != 0 || session != generation) return;
            var core = browser.CoreWebView2;
            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.AreBrowserAcceleratorKeysEnabled = false;
            core.Settings.IsPasswordAutosaveEnabled = false;
            core.Settings.IsGeneralAutofillEnabled = false;
            core.Settings.IsWebMessageEnabled = true;
            core.SetVirtualHostNameToFolderMapping("triobridge.local", ui, CoreWebView2HostResourceAccessKind.Deny);
            core.NavigationStarting += (sender, e) => {
                e.Cancel = !TrustedPage(e.Uri) || loaded;
            };
            core.NavigationCompleted += (sender, e) => {
                if (e.IsSuccess) loaded = true;
                else if (stopped == 0 && e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    Fail("无法加载三桥 AI 的界面，请关闭并重新打开。");
            };
            core.FrameNavigationStarting += (sender, e) => { e.Cancel = true; };
            core.NewWindowRequested += (sender, e) => { e.Handled = true; };
            core.DownloadStarting += Download;
            core.DocumentTitleChanged += (sender, e) => TitleChanged(core.DocumentTitle);
            core.PermissionRequested += (sender, e) => {
                e.State = CoreWebView2PermissionState.Deny;
                e.SavesInProfile = false;
                e.Handled = true;
            };
            core.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
            core.WebResourceRequested += (sender, e) => {
                if (!LocalResource(e.Request.Uri) && !LocalBlob(e.Request.Uri) &&
                    !(e.Request.Uri.StartsWith("data:", StringComparison.Ordinal) &&
                      e.ResourceContext == CoreWebView2WebResourceContext.Image))
                    e.Response = environment.CreateWebResourceResponse(null, 403, "Forbidden", "");
            };
            core.ProcessFailed += (sender, e) => {
                if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited ||
                    e.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessExited)
                    Fail("三桥 AI 的界面已停止，请关闭并重新打开。");
            };
            core.WebMessageReceived += WebMessage;
            await core.AddScriptToExecuteOnDocumentCreatedAsync(BridgeScript(host));
            if (stopped != 0 || session != generation) return;
            StartWorker(session);
            if (AsksHowToStart)
            {
                var answer = await HowToStart();
                if (stopped != 0 || session != generation) return;
                object said;
                english = answer.TryGetValue("english", out said) && true.Equals(said);
                string script = Field(answer, "script");
                if (script != null) await core.AddScriptToExecuteOnDocumentCreatedAsync(script);
                if (stopped != 0 || session != generation) return;
            }
            core.Navigate(PageUrl);
        }
        catch (WebView2RuntimeNotFoundException)
        {
            if (session != generation) return;
            Fail("三桥 AI 需要 Microsoft Edge WebView2 Runtime，这台电脑上没有。" +
                 "请点“从微软下载”，运行下载的程序，装好后点“重新打开" + Place + "”。\n\n" +
                 "不能上网时，请在另一台电脑打开 developer.microsoft.com/microsoft-edge/webview2，" +
                 "下载对应处理器的 Evergreen Standalone Installer，复制过来运行。\n\n" +
                 "TrioBridge AI needs Microsoft Edge WebView2 Runtime, which this PC doesn’t have. " +
                 "Choose Download from Microsoft, run it, then choose Open again.",
                 RuntimeDownload);
        }
        catch (Exception e)
        {
            if (session != generation) return;
            Fail(e is InvalidOperationException ? e.Message :
                 "无法启动三桥 AI，请关闭 Office 后重新运行安装程序。");
        }
    }
    protected static string DataFolder
    {
        get
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TrioBridge AI");
        }
    }
    async Task<Dictionary<string, object>> HowToStart()
    {
        starting = new TaskCompletionSource<Dictionary<string, object>>();
        await SendWorker(new { id = 0, method = "start" });
        return await starting.Task;
    }
    internal static string BridgeScript(string hostName)
    {
        if (!ValidHost(hostName)) throw new ArgumentException("hostName");
        return @"(() => {
  'use strict';
  if (window !== window.top || location.href.split('#')[0] !== 'https://triobridge.local/offline.html') return;
  const channel = window.chrome.webview;
  const prefix = crypto.randomUUID();
  const pending = new Map();
  let counter = 0, disconnected = '';
  function invoke(method, fields) {
    if (disconnected) return Promise.reject(new Error(disconnected));
    const id = prefix + ':' + (++counter);
    return new Promise((resolve, reject) => {
      pending.set(id, {resolve, reject});
      try { channel.postMessage(Object.assign({id, method}, fields)); }
      catch (error) { pending.delete(id); reject(error); }
    });
  }
  channel.addEventListener('message', event => {
    const message = event.data;
    if (!message || typeof message !== 'object') return;
    if (message.type === 'disconnect') {
      disconnected = message.message || '三桥 AI 已断开，请关闭并重新打开。';
      for (const call of pending.values()) call.reject(new Error(disconnected));
      pending.clear();
      return;
    }
    const call = pending.get(message.id);
    if (!call) return;
    pending.delete(message.id);
    if (message.ok === true) call.resolve(message.value);
    else call.reject(new Error(message.message || '三桥 AI 未能完成操作。'));
  });
  Object.defineProperty(window, 'trioWorkbench', {value: Object.freeze({
    host: '" + hostName + @"',
    model: (requestId, action, payload) => invoke('model', {requestId, action, payload}),
    cancel: requestId => { if (!disconnected) channel.postMessage({method: 'cancel', requestId}); },
    office: (action, data) => invoke('office', {action, data}),
    app: (action, data) => invoke('app', {action, data}),
    kept: (action, data) => invoke('kept', {action, data})
  }), writable: false, configurable: false});
})();";
    }
    static JavaScriptSerializer Serializer()
    {
        return new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 80 };
    }
    static string Field(Dictionary<string, object> message, string key)
    {
        object value;
        return message.TryGetValue(key, out value) ? value as string : null;
    }
    internal static bool ValidRequest(Dictionary<string, object> message)
    {
        string method = Field(message, "method"), requestId = Field(message, "requestId");
        string[] keys = method == "cancel" ? new[] { "method", "requestId" }
            : method == "model" ? new[] { "id", "method", "requestId", "action", "payload" }
            : new[] { "id", "method", "action", "data" };
        foreach (string key in message.Keys)
            if (Array.IndexOf(keys, key) < 0) return false;
        Guid guid;
        if (method == "cancel") return Guid.TryParse(requestId, out guid);
        string id = Field(message, "id"), action = Field(message, "action");
        if (string.IsNullOrEmpty(id) || id.Length > 100) return false;
        if (method == "model")
            return Guid.TryParse(requestId, out guid) && Field(message, "payload") != null &&
                   (action == "state" || action == "language" || action == "complete" || action == "activate" ||
                    action == "delete" || action == "import" || action == "upsert");
        if (method == "app")
            return action == "state" || action == "check" || action == "daily" || action == "install";
        if (method == "kept")
            return action == "list" || action == "read" || action == "write" || action == "delete" ||
                   action == "settings" || action == "save" || action == "forget";
        return method == "office" &&
               (action == "release" || action == "file" || action == "selection" || action == "target" ||
                action == "presentation" || action == "presentationOverview" ||
                action == "presentationSlides" || action == "presentationDetails" ||
                action == "presentationCopy" || action == "presentationTarget" || action == "write" ||
                action == "edit" || action == "create" || action == "append" ||
                action == "duplicate" || action == "remove" || action == "restore" ||
                action == "writeTexts" || action == "eraseShapes" ||
                action == "workbook" || action == "workbookRun" ||
                action == "document" || action == "documentRun");
    }
    async void WebMessage(object sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        if (stopped != 0 || !TrustedPage(e.Source) || !TrustedPage(((WebView2)browserControl).CoreWebView2.Source))
            return;
        int session = generation;
        string id = null;
        try
        {
            var message = Serializer().DeserializeObject(e.WebMessageAsJson) as Dictionary<string, object>;
            if (message == null || !ValidRequest(message)) return;
            id = Field(message, "id");
            if (Field(message, "method") == "cancel")
            {
                // Only this pane's outstanding model calls can be cancelled.
                if (requests.ContainsValue(Field(message, "requestId"))) await SendWorker(message);
                return;
            }
            if (pending.Contains(id)) return;
            if (pending.Count >= 32)
                throw new InvalidOperationException("请求繁忙，请稍后重试。");
            pending.Add(id);
            if (Field(message, "method") == "model") requests[id] = Field(message, "requestId");
            await SendWorker(message);
        }
        catch (Exception e2)
        {
            if (id != null && stopped == 0 && session == generation)
            {
                pending.Remove(id);
                requests.Remove(id);
                Post(new { id = id, ok = false, message = e2 is InvalidOperationException ? e2.Message : "三桥 AI 已断开，请关闭并重新打开。" });
            }
        }
    }
    void StartWorker(int session)
    {
        string executable = Path.Combine(Root, "node.exe");
        string script = Path.Combine(Root, "resources", "app", WorkerScript);
        if (!File.Exists(executable) || !File.Exists(script))
            throw new InvalidOperationException("工作台文件缺失，请重新解压安装包并运行安装程序。");
        var start = new ProcessStartInfo(executable, "\"" + script + "\" " + host) {
            WorkingDirectory = Root, UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
            StandardOutputEncoding = new UTF8Encoding(false), StandardErrorEncoding = new UTF8Encoding(false)
        };
        // Node options inherited from outside must not inject modules into the worker.
        start.EnvironmentVariables.Remove("NODE_OPTIONS");
        start.EnvironmentVariables.Remove("NODE_PATH");
        var process = new Process { StartInfo = start };
        if (!process.Start()) throw new InvalidOperationException("无法启动工作台后台进程。");
        worker = process;
        workerInput = new StreamWriter(process.StandardInput.BaseStream, new UTF8Encoding(false));
        Task.Run(() => ReadWorker(process, session));
        Task.Run(async () => {
            // Drain stderr without retaining model contents or blocking stdout.
            var buffer = new char[4096];
            try { while (await process.StandardError.ReadAsync(buffer, 0, buffer.Length) > 0) { } }
            catch (Exception) { }
        });
    }
    async Task SendWorker(object message)
    {
        string line = Serializer().Serialize(message);
        int session = generation;
        var writer = workerInput;
        await outputLock.WaitAsync().ConfigureAwait(false);
        try
        {
            if (stopped != 0 || session != generation || writer == null)
                throw new InvalidOperationException("三桥 AI 已断开，请关闭并重新打开。");
            await writer.WriteLineAsync(line).ConfigureAwait(false);
            await writer.FlushAsync().ConfigureAwait(false);
        }
        finally { outputLock.Release(); }
    }
    async Task ReadWorker(Process process, int session)
    {
        try
        {
            string line;
            while (stopped == 0 && session == generation && (line = await process.StandardOutput.ReadLineAsync().ConfigureAwait(false)) != null)
            {
                var message = Serializer().DeserializeObject(line) as Dictionary<string, object>;
                if (message == null) throw new InvalidDataException();
                OnUi(() => ReceiveWorker(message), session);
            }
        }
        catch (Exception) { }
        OnUi(() => Fail("三桥 AI 的后台进程已断开，请关闭并重新打开。"), session);
    }
    async void ReceiveWorker(Dictionary<string, object> message)
    {
        if (stopped != 0) return;
        int session = generation;
        string call = Field(message, "call");
        if (call != null)
        {
            object reply;
            try
            {
                RequireUiThread();
                string op = Field(message, "op");
                object value;
                if (op == "native")
                {
                    object request;
                    var q = message.TryGetValue("request", out request) ? request as Dictionary<string, object> : null;
                    if (q == null) throw new InvalidOperationException("无效的 Office 操作。");
                    value = Native(q);
                }
                else if (op == "saveDeck") value = SaveDeck();
                else throw new InvalidOperationException("未知的操作。");
                reply = new { reply = call, ok = true, value = value };
            }
            catch (Exception e)
            {
                reply = new { reply = call, ok = false, message = e is InvalidOperationException ? e.Message :
                    "无法完成 Office 操作。请打开可编辑文档，检查当前选区，然后重试。" };
            }
            try { await SendWorker(reply); }
            catch (Exception) { if (session == generation) Fail("三桥 AI 的后台进程已断开，请关闭并重新打开。"); }
            return;
        }
        object number;
        if (starting != null && message.TryGetValue("id", out number) && 0.Equals(number))
        {
            object start;
            message.TryGetValue("value", out start);
            starting.TrySetResult(start as Dictionary<string, object> ?? new Dictionary<string, object>());
            return;
        }
        string id = Field(message, "id");
        if (id != null && pending.Remove(id))
        {
            if (requests.Remove(id))
            {
                object value, body;
                var reply = message.TryGetValue("value", out value) ? value as Dictionary<string, object> : null;
                var state = reply != null && reply.TryGetValue("body", out body) ? body as Dictionary<string, object> : null;
                object revision;
                long nextRevision;
                if (state != null && state.TryGetValue("languageRevision", out revision) &&
                    long.TryParse(Convert.ToString(revision, CultureInfo.InvariantCulture), out nextRevision) &&
                    nextRevision > languageRevision)
                {
                    languageRevision = nextRevision;
                    english = Field(state, "uiLanguage") == "en";
                }
            }
            Post(message);
        }
    }
    [DllImport("user32.dll")]
    static extern IntPtr GetAncestor(IntPtr window, uint flags);
    sealed class DialogOwner : IWin32Window
    {
        readonly IntPtr handle;
        public DialogOwner(IntPtr value) { handle = value; }
        public IntPtr Handle { get { return handle; } }
    }
    protected IWin32Window OwnerWindow()
    {
        IntPtr owner = GetAncestor(Handle, 2);
        return new DialogOwner(owner == IntPtr.Zero ? Handle : owner);
    }
    void Download(object sender, CoreWebView2DownloadStartingEventArgs e)
    {
        e.Cancel = true;
        e.Handled = true;
        if (stopped != 0 || !LocalBlob(e.DownloadOperation.Uri) ||
            !TrustedPage(((WebView2)browserControl).CoreWebView2.Source)) return;
        int session = generation;
        var deferral = e.GetDeferral();
        // WebView2 forbids nested modal loops inside its own event callback.
        BeginInvoke(new Action(() => {
            try
            {
                if (stopped != 0 || session != generation) return;
                CheckOwner();
                using (var dialog = new SaveFileDialog())
                {
                    dialog.Title = english ? "Save file" : "保存文件";
                    dialog.FileName = Path.GetFileName(e.ResultFilePath);
                    dialog.OverwritePrompt = true;
                    dialog.RestoreDirectory = true;
                    if (dialog.ShowDialog(OwnerWindow()) == DialogResult.OK)
                    {
                        e.ResultFilePath = dialog.FileName;
                        e.Cancel = false;
                    }
                }
            }
            catch (Exception) { e.Cancel = true; }
            finally { deferral.Complete(); }
        }));
    }
    string SaveDeck()
    {
        CheckOwner();
        using (var dialog = new SaveFileDialog())
        {
            dialog.Title = DeckTitle;
            dialog.FileName = english ? "TrioBridge presentation.pptx" : "三桥演示稿.pptx";
            dialog.DefaultExt = "pptx";
            dialog.Filter = english ? "PowerPoint presentation (*.pptx)|*.pptx" : "PowerPoint 演示文稿 (*.pptx)|*.pptx";
            dialog.AddExtension = true;
            dialog.OverwritePrompt = true;
            dialog.RestoreDirectory = true;
            return dialog.ShowDialog(OwnerWindow()) == DialogResult.OK
                ? dialog.FileName : null;
        }
    }
    void OnUi(Action action, int session)
    {
        if (stopped != 0 || session != generation || !IsHandleCreated) return;
        try { BeginInvoke(new Action(() => { if (stopped == 0 && session == generation) action(); })); }
        catch (InvalidOperationException) { }
    }
    void Post(object message)
    {
        if (browserControl != null) PostToBrowser(message);
    }
    [MethodImpl(MethodImplOptions.NoInlining)]
    void PostToBrowser(object message)
    {
        var browser = browserControl as WebView2;
        if (browser != null && browser.CoreWebView2 != null && TrustedPage(browser.CoreWebView2.Source))
        {
            try { browser.CoreWebView2.PostWebMessageAsJson(Serializer().Serialize(message)); }
            catch (InvalidOperationException) { }
            catch (COMException) { }
        }
    }
    void SetStatus(string message)
    {
        var label = new Label { Dock = DockStyle.Fill, AutoSize = false, Padding = new Padding(20),
                                Text = message, ForeColor = Color.FromArgb(45, 55, 72) };
        Controls.Add(label);
        label.BringToFront();
    }
    void Fail(string message, string download = null)
    {
        if (stopped != 0) return;
        Post(new { type = "disconnect", message = message });
        Stop(false);
        SetStatus(message);
        var retry = new Button { Text = "重新打开" + Place + " · Open again", Dock = DockStyle.Bottom, Height = 38 };
        retry.Click += (sender, e) => {
            if (!Bound) return;
            stopped = 0;
            initializing = false;
            loaded = false;
            cache = null;
            foreach (Control child in new List<Control>(ControlItems())) child.Dispose();
            SetStatus("正在打开三桥 AI…");
            StartWhenReady();
        };
        Controls.Add(retry);
        retry.BringToFront();
        if (download == null) return;
        var open = new Button { Text = "从微软下载 · Download from Microsoft", Dock = DockStyle.Bottom, Height = 38 };
        open.Click += (sender, e) => {
            try { Process.Start(new ProcessStartInfo(download) { UseShellExecute = true }); }
            catch (Exception) { open.Text = "请在浏览器中打开 " + download; }
        };
        Controls.Add(open);
        open.BringToFront();
    }
    IEnumerable<Control> ControlItems()
    {
        foreach (Control control in Controls) yield return control;
    }
    protected virtual void Release() { }
    void Stop(bool releaseBinding = true)
    {
        if (releaseBinding) Release();
        if (Interlocked.Exchange(ref stopped, 1) != 0) return;
        generation++;
        pending.Clear();
        requests.Clear();
        var process = worker;
        var input = workerInput;
        worker = null;
        workerInput = null;
        if (browserControl != null)
        {
            browserControl.Dispose();
            browserControl = null;
        }
        string unused = cache;
        Task.Run(async () => {
            bool acquired = await outputLock.WaitAsync(250).ConfigureAwait(false);
            if (acquired)
            {
                try { if (input != null) input.Dispose(); }
                catch (Exception) { }
                finally { outputLock.Release(); }
            }
            else if (process != null)
            {
                // A worker that stopped reading cannot hold teardown behind a full pipe.
                try { if (input != null) input.BaseStream.Dispose(); } catch (Exception) { }
                try { process.Kill(); } catch (Exception) { }
            }
            if (process != null)
            {
                try { if (!process.WaitForExit(1500)) process.Kill(); }
                catch (Exception) { }
                finally { process.Dispose(); }
            }
            // WebView's renderer exits asynchronously after its control is disposed.
            for (int attempt = 0; unused != null && attempt < 5; attempt++)
            {
                try { if (Directory.Exists(unused)) Directory.Delete(unused, true); break; }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                await Task.Delay(500).ConfigureAwait(false);
            }
        });
    }
    protected override void OnHandleDestroyed(EventArgs e)
    {
        if (!RecreatingHandle) Stop();
        base.OnHandleDestroyed(e);
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing) Stop();
        base.Dispose(disposing);
    }
}
}
