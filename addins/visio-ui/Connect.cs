using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;

[assembly: ComVisible(false)]
[assembly: System.Runtime.Versioning.TargetFramework(".NETFramework,Version=v4.8")]

namespace OfficeGit.VisioAddin
{
    [ComVisible(true), Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] ext_ConnectMode connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] ext_DisconnectMode removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    public enum ext_ConnectMode { ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2, ext_cm_CommandLine = 3, ext_cm_Solution = 4, ext_cm_UISetup = 5 }
    public enum ext_DisconnectMode { ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1, ext_dm_UISetupComplete = 2, ext_dm_SolutionClosed = 3 }

    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("E21264FC-12CB-4ED2-B654-BAE096353BA6"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void OnCommit([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(2)] void OnHistory([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void OnRefresh([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(4)] void OnOpenGraph([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(5)] void OnRemote([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(6)] void OnSettings([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(7)] void OnCompareLatest([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(8)] void OnNewBranch([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(9)] void OnSwitchBranch([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(10)] void OnDeleteBranch([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(11)] void OnPreview([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(12)] void OnSaveCopy([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(13)] void OnRestore([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(14)] void OnAddDoc([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(15)] void OnPull([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(16)] void OnPush([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("50F7950E-99C1-4C9B-A951-D79443646792"), ProgId("OfficeGit.VisioAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
    {
        private readonly Dictionary<int, DockedPane> panes = new Dictionary<int, DockedPane>();
        private dynamic visio;

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom) { visio = application; }
        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui""><ribbon><tabs>
  <tab id=""OfficeGitTab"" label=""OfficeGit"">
  <group id=""OfficeGitReviewGroup"" label=""提交与审阅"">
    <button id=""OfficeGitCommit"" label=""提交版本"" size=""large"" imageMso=""FileSaveAs"" onAction=""OnCommit"" />
    <button id=""OfficeGitHistory"" label=""提交图"" size=""large"" imageMso=""ChartTypeLineInsertGallery"" onAction=""OnHistory"" />
    <button id=""OfficeGitCompareLatest"" label=""对比版本"" size=""large"" imageMso=""ReviewCompareTwoVersions"" onAction=""OnCompareLatest"" />
  </group>
  <group id=""OfficeGitBranchGroup"" label=""分支"">
    <button id=""OfficeGitNewBranch"" label=""新建分支"" size=""normal"" imageMso=""OutlineShowDetail"" onAction=""OnNewBranch"" />
    <button id=""OfficeGitSwitchBranch"" label=""切换分支"" size=""normal"" imageMso=""GoTo"" onAction=""OnSwitchBranch"" />
    <button id=""OfficeGitDeleteBranch"" label=""删除分支"" size=""normal"" imageMso=""Delete"" onAction=""OnDeleteBranch"" />
  </group>
  <group id=""OfficeGitHistoryGroup"" label=""历史旧版"">
    <button id=""OfficeGitPreview"" label=""预览旧版"" size=""normal"" imageMso=""PrintPreviewAndPrint"" onAction=""OnPreview"" />
    <button id=""OfficeGitSaveCopy"" label=""另存旧版"" size=""normal"" imageMso=""FileSaveAsOtherFormats"" onAction=""OnSaveCopy"" />
    <button id=""OfficeGitRestore"" label=""恢复旧版"" size=""normal"" imageMso=""Undo"" onAction=""OnRestore"" />
  </group>
  <group id=""OfficeGitProjectGroup"" label=""项目管理"">
    <button id=""OfficeGitAddDoc"" label=""登记文档"" size=""large"" imageMso=""FileNewDefault"" onAction=""OnAddDoc"" />
    <button id=""OfficeGitRefresh"" label=""刷新状态"" size=""large"" imageMso=""RefreshAll"" onAction=""OnRefresh"" />
  </group>
  <group id=""OfficeGitRemoteGroup"" label=""远程协作"">
    <button id=""OfficeGitPull"" label=""拉取"" size=""normal"" imageMso=""ImportMoreMenu"" onAction=""OnPull"" />
    <button id=""OfficeGitPush"" label=""推送"" size=""normal"" imageMso=""ExportMoreMenu"" onAction=""OnPush"" />
    <button id=""OfficeGitRemote"" label=""关联仓库"" size=""normal"" imageMso=""WebPagePreview"" onAction=""OnRemote"" />
  </group>
  <group id=""OfficeGitSettingsGroup"" label=""设置"">
    <button id=""OfficeGitSettings"" label=""连接设置"" size=""large"" imageMso=""FileProperties"" onAction=""OnSettings"" />
  </group>
  </tab>
</tabs></ribbon></customUI>";
        }

        public void OnCommit(object control) { ShowPane("commit"); }
        public void OnHistory(object control) { ShowPane("history"); }
        public void OnRefresh(object control) { ShowPane("refresh"); }
        public void OnOpenGraph(object control) { ShowPane("history"); }
        public void OnRemote(object control) { ShowPane("remote"); }
        public void OnSettings(object control) { ShowPane("settings"); }
        public void OnCompareLatest(object control) { ShowPane("compare-latest"); }
        public void OnNewBranch(object control) { ShowPane("new-branch"); }
        public void OnSwitchBranch(object control) { ShowPane("switch-branch"); }
        public void OnDeleteBranch(object control) { ShowPane("delete-branch"); }
        public void OnPreview(object control) { ShowPane("preview"); }
        public void OnSaveCopy(object control) { ShowPane("save-copy"); }
        public void OnRestore(object control) { ShowPane("restore"); }
        public void OnAddDoc(object control) { ShowPane("add"); }
        public void OnPull(object control) { ShowPane("pull"); }
        public void OnPush(object control) { ShowPane("push"); }

        private void ShowPane(string action)
        {
            try
            {
                object window = visio == null ? null : visio.ActiveWindow;
                if (window == null || (object)visio.ActiveDocument == null)
                    throw new InvalidOperationException("请先打开绘图文档。");
                int windowId = (int)((dynamic)window).WindowHandle32;
                DockedPane pane;
                if (!panes.TryGetValue(windowId, out pane))
                {
                    pane = new DockedPane(window, () => ReadDrawing(windowId), () => panes.Remove(windowId));
                    panes.Add(windowId, pane);
                }
                pane.Show(action);
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "OfficeGit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private DrawingState ReadDrawing(int windowId)
        {
            try
            {
                if (visio == null) return new DrawingState { Label = "Visio 已断开。" };
                dynamic window = visio.ActiveWindow;
                if (window == null || (int)window.WindowHandle32 != windowId)
                    return new DrawingState { Label = "请激活此窗格所在的绘图文档窗口。" };
                dynamic drawing = visio.ActiveDocument;
                if (drawing == null) return new DrawingState { Label = "没有活动绘图文档。" };
                string path = (string)drawing.FullName;
                bool saved = (bool)drawing.Saved;
                if (!OfficeGitBridge.IsAbsolutePath(path))
                    return new DrawingState { Label = "请先将绘图文档保存到本地文件系统。" };
                return new DrawingState { Path = path, Saved = saved, Label = Path.GetFileName(path) +
                    (saved ? " · Visio 已保存" : " · Visio 有未保存修改") };
            }
            catch (Exception error)
            {
                if (!(error is COMException) && !(error is RuntimeBinderException) && !(error is InvalidCastException)) throw;
                return new DrawingState { Label = "暂时无法读取绘图文档状态，请刷新。" };
            }
        }

        private void Disconnect()
        {
            visio = null;
            var closing = new List<DockedPane>(panes.Values);
            panes.Clear();
            foreach (var pane in closing) pane.Dispose();
        }

        private sealed class DockedPane : NativeWindow, IDisposable
        {
            private const int VisAnchorBarAddon = 10;
            private const int VisWSDockedRight = 0x4;
            private const int VisWSVisible = 0x08000000;
            private const int WmSize = 0x0005;
            private const int WmDestroy = 0x0002;
            private readonly dynamic anchor;
            private readonly HistoryPaneControl history = new HistoryPaneControl();
            private readonly Action detached;

            internal DockedPane(object drawingWindow, Func<DrawingState> reader, Action detached)
            {
                this.detached = detached;
                try
                {
                    anchor = ((dynamic)drawingWindow).Windows.Add("OfficeGit 提交图", VisWSVisible | VisWSDockedRight,
                        VisAnchorBarAddon, Type.Missing, Type.Missing, 410, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    var handle = new IntPtr((int)anchor.WindowHandle32);
                    if (handle == IntPtr.Zero) throw new InvalidOperationException("Visio 未返回停靠窗口句柄。");
                    AssignHandle(handle);
                    history.Bind(reader);
                    history.Attach(handle);
                    ResizeContent();
                }
                catch
                {
                    Dispose();
                    throw;
                }
            }

            internal void Show(string action)
            {
                anchor.Visible = true;
                history.InvokeRibbonAction(action);
            }

            protected override void WndProc(ref Message message)
            {
                if (message.Msg == WmDestroy)
                {
                    detached();
                    history.Dispose();
                }
                base.WndProc(ref message);
                if (message.Msg == WmSize) ResizeContent();
            }

            private void ResizeContent()
            {
                ClientRect area;
                if (Handle != IntPtr.Zero && !history.IsDisposed && GetClientRect(Handle, out area))
                    history.SetBounds(0, 0, area.Right, area.Bottom);
            }

            public void Dispose()
            {
                if (Handle != IntPtr.Zero) ReleaseHandle();
                try { history.Dispose(); }
                finally
                {
                    try { if (anchor != null) anchor.Close(); }
                    catch (COMException) { }
                }
            }

            [StructLayout(LayoutKind.Sequential)]
            private struct ClientRect { internal int Left, Top, Right, Bottom; }

            [DllImport("user32.dll")]
            [return: MarshalAs(UnmanagedType.Bool)]
            private static extern bool GetClientRect(IntPtr window, out ClientRect area);
        }
    }
}
