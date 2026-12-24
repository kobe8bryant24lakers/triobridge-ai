using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace TrioBridge
{
[ComVisible(true)]
[Guid("B810F627-276D-4B11-82BC-E7A294068FA0")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface ITaskPane
{
    [DispId(1)]
    void Attach([MarshalAs(UnmanagedType.IDispatch)] object application,
                [MarshalAs(UnmanagedType.IDispatch)] object window, string hostName);
}

[ComVisible(true)]
[Guid("640D4723-A40B-46E5-A862-30C4254606D4")]
[ProgId("TrioBridge.TaskPane")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(ITaskPane))]
public sealed class TaskPane : WebPage, ITaskPane
{
    object officeApplication, officeWindow;

    protected override string Place { get { return "侧边栏"; } }
    protected override string WorkerScript { get { return "pane-worker.mjs"; } }
    protected override string DeckTitle { get { return english ? "Save PowerPoint file" : "保存 PowerPoint 文件"; } }
    protected override bool Bound { get { return officeApplication != null && officeWindow != null; } }
    protected override void CheckOwner() { Office.CheckWindow(officeApplication, officeWindow); }
    protected override object Native(Dictionary<string, object> request)
    {
        return Office.Dispatch(officeApplication, officeWindow, host, request);
    }
    protected override void Release()
    {
        // These RCWs may be shared with other Office components. Never forcibly
        // release them; discard only our own references on the owning UI thread.
        officeApplication = null;
        officeWindow = null;
    }
    public void Attach(object application, object window, string hostName)
    {
        RequireUiThread();
        if (Stopped) throw new InvalidOperationException("侧边栏已关闭，请重新打开。");
        if (!ValidHost(hostName) || application == null || window == null)
            throw new InvalidOperationException("无法绑定 Office 窗口。");
        if (Bound)
        {
            if (host != hostName || !Office.SameInstance(officeApplication, application) ||
                !Office.SameInstance(officeWindow, window))
                throw new InvalidOperationException("侧边栏已绑定另一个 Office 窗口。");
            return;
        }
        dynamic suppliedWindow = window;
        if (!Office.SameInstance(application, (object)suppliedWindow.Application))
            throw new InvalidOperationException("Office 应用与窗口不一致。");
        Office.CheckWindow(application, window);
        host = hostName;
        officeApplication = application;
        officeWindow = window;
        // Creating the handle on the Office thread installs WinForms' synchronization
        // context before any async WebView initialization or pipe callback.
        if (!IsHandleCreated) CreateControl();
        StartWhenReady();
    }
}
}
