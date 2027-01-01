using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;

[assembly: ComVisible(false)]

namespace OfficeGit.ExcelAddin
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

    [ComVisible(true), Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory factory);
    }

    [ComVisible(true), Guid("000C033D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface ICTPFactory
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.Interface)]
        _CustomTaskPane CreateCTP([In, MarshalAs(UnmanagedType.BStr)] string progId,
            [In, MarshalAs(UnmanagedType.BStr)] string title, [In, Optional, MarshalAs(UnmanagedType.Struct)] object parent);
    }

    [ComVisible(true), Guid("000C033B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface _CustomTaskPane
    {
        string Title { [DispId(0)] [return: MarshalAs(UnmanagedType.BStr)] get; }
        object Application { [DispId(1)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        object Window { [DispId(2)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        bool Visible { [DispId(3)] get; [DispId(3)] [param: In] set; }
        object ContentControl { [DispId(4)] [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        int Height { [DispId(5)] get; [DispId(5)] [param: In] set; }
        int Width { [DispId(6)] get; [DispId(6)] [param: In] set; }
        MsoCTPDockPosition DockPosition { [DispId(7)] get; [DispId(7)] [param: In] set; }
        MsoCTPDockPositionRestrict DockPositionRestrict { [DispId(8)] get; [DispId(8)] [param: In] set; }
        [DispId(9)] void Delete();
    }

    public enum MsoCTPDockPosition { msoCTPDockPositionLeft = 0, msoCTPDockPositionTop = 1, msoCTPDockPositionRight = 2, msoCTPDockPositionBottom = 3, msoCTPDockPositionFloating = 4 }
    public enum MsoCTPDockPositionRestrict { msoCTPDockPositionRestrictNone = 0, msoCTPDockPositionRestrictNoChange = 1, msoCTPDockPositionRestrictNoHorizontal = 2, msoCTPDockPositionRestrictNoVertical = 3 }

    [ComVisible(true), Guid("7CF11789-EC2B-4CB0-B3DD-809A9139836F"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void OnCommit([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(2)] void OnHistory([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void OnRefresh([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(4)] void OnOpenGraph([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("F16353FF-8A03-4C21-A218-E010166DF78A"), ProgId("OfficeGit.ExcelAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonCallbacks
    {
        private const string PaneProgId = "OfficeGit.ExcelAddin.HistoryPane";
        private readonly Dictionary<int, _CustomTaskPane> panes = new Dictionary<int, _CustomTaskPane>();
        private dynamic excel;
        private ICTPFactory factory;
        private ServeHost serveHost;

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom) { excel = application; }
        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void CTPFactoryAvailable(ICTPFactory availableFactory) { factory = availableFactory; }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui""><ribbon><tabs>
  <tab id=""OfficeGitTab"" label=""OfficeGit"">
  <group id=""OfficeGitReviewGroup"" label=""提交与审阅"">
    <button id=""OfficeGitCommit"" label=""提交版本"" onAction=""OnCommit"" />
  </group>
  <group id=""OfficeGitBranchGroup"" label=""分支"">
    <button id=""OfficeGitBranch"" label=""查看当前分支"" onAction=""OnHistory"" />
  </group>
  <group id=""OfficeGitHistoryGroup"" label=""历史旧版"">
    <button id=""OfficeGitHistory"" label=""提交历史"" onAction=""OnHistory"" />
    <button id=""OfficeGitGraph"" label=""在浏览器打开完整提交图"" onAction=""OnOpenGraph"" />
  </group>
  <group id=""OfficeGitProjectGroup"" label=""项目管理"">
    <button id=""OfficeGitRefresh"" label=""刷新工作簿状态"" onAction=""OnRefresh"" />
  </group>
  <group id=""OfficeGitRemoteGroup"" label=""远程协作"">
    <labelControl id=""OfficeGitRemoteInfo"" label=""请使用命令行"" />
  </group>
  <group id=""OfficeGitSettingsGroup"" label=""设置"">
    <labelControl id=""OfficeGitSettingsInfo"" label=""通过 OFFICEGIT_BIN 配置"" />
  </group>
  </tab>
</tabs></ribbon></customUI>";
        }

        public void OnCommit(object control) { ShowPane(true); }
        public void OnHistory(object control) { ShowPane(false); }
        public void OnRefresh(object control) { ShowPane(false); }
        public void OnOpenGraph(object control)
        {
            OpenGraph(() =>
            {
                if (excel == null) throw new InvalidOperationException("Excel 已断开。");
                dynamic window = excel.ActiveWindow;
                if (window == null) throw new InvalidOperationException("请先打开工作簿。");
                return ReadWorkbook((int)window.Hwnd);
            });
        }

        private void OpenGraph(Func<WorkbookState> reader)
        {
            var previousContext = SynchronizationContext.Current;
            if (!(previousContext is WindowsFormsSynchronizationContext))
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
            try { OpenGraphAsync(reader); }
            finally { SynchronizationContext.SetSynchronizationContext(previousContext); }
        }

        private async void OpenGraphAsync(Func<WorkbookState> reader)
        {
            ServeHost host = null;
            try
            {
                var workbook = reader();
                if (workbook.Path == null) throw new InvalidOperationException(workbook.Label);
                string workspace = OfficeGitBridge.FindWorkspace(workbook.Path);
                if (serveHost == null || !serveHost.IsRunning ||
                    !string.Equals(serveHost.Workspace, workspace, StringComparison.OrdinalIgnoreCase))
                {
                    StopServeHost();
                    serveHost = new ServeHost(workspace);
                }
                host = serveHost;
                Uri url = await host.GetGraphUrlAsync(workbook.Path);
                if (serveHost != host || !string.Equals(reader().Path, workbook.Path, StringComparison.OrdinalIgnoreCase)) return;
                using (System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(url.AbsoluteUri) { UseShellExecute = true })) { }
            }
            catch (Exception error)
            {
                if (host != null && serveHost != host) return;
                if (host != null) StopServeHost();
                MessageBox.Show(error.Message, "OfficeGit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void StopServeHost()
        {
            var host = serveHost;
            serveHost = null;
            if (host != null) host.Dispose();
        }

        private async void ShowPane(bool focusMessage)
        {
            try
            {
                if (factory == null || excel == null) throw new InvalidOperationException("Excel 尚未提供任务窗格服务。");
                object window = excel.ActiveWindow;
                if (window == null) throw new InvalidOperationException("请先打开工作簿。");
                int windowId = (int)((dynamic)window).Hwnd;
                _CustomTaskPane pane;
                HistoryPaneControl history = null;
                if (panes.TryGetValue(windowId, out pane))
                {
                    try { history = (HistoryPaneControl)pane.ContentControl; }
                    catch (COMException) { panes.Remove(windowId); pane = null; }
                }
                if (pane == null)
                {
                    pane = factory.CreateCTP(PaneProgId, "OfficeGit 提交历史", window);
                    panes.Add(windowId, pane);
                    pane.Width = 410;
                    history = (HistoryPaneControl)pane.ContentControl;
                }
                history.Bind(() => ReadWorkbook(windowId));
                history.OpenGraph = () => OpenGraph(() => ReadWorkbook(windowId));
                pane.Visible = true;
                await history.RefreshAsync(false);
                if (focusMessage && !history.IsDisposed) history.FocusMessage();
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "OfficeGit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private WorkbookState ReadWorkbook(int windowId)
        {
            try
            {
                if (excel == null) return new WorkbookState { Label = "Excel 已断开。" };
                dynamic window = excel.ActiveWindow;
                if (window == null || (int)window.Hwnd != windowId)
                    return new WorkbookState { Label = "请激活此窗格所在的工作簿窗口。" };
                dynamic workbook = excel.ActiveWorkbook;
                if (workbook == null) return new WorkbookState { Label = "没有活动工作簿。" };
                string path = (string)workbook.FullName;
                bool saved = (bool)workbook.Saved;
                if (!OfficeGitBridge.IsAbsolutePath(path))
                    return new WorkbookState { Label = "请先将工作簿保存到本地文件系统。" };
                return new WorkbookState { Path = path, Saved = saved, Label = Path.GetFileName(path) +
                    (saved ? " · Excel 已保存" : " · Excel 有未保存修改") };
            }
            catch (Exception error)
            {
                if (!(error is COMException) && !(error is RuntimeBinderException) && !(error is InvalidCastException)) throw;
                return new WorkbookState { Label = "暂时无法读取工作簿状态，请刷新。" };
            }
        }

        private void Disconnect()
        {
            excel = null;
            factory = null;
            StopServeHost();
            foreach (var pane in panes.Values)
            {
                try { pane.Delete(); }
                catch (COMException) { }
            }
            panes.Clear();
        }
    }
}
