using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;

[assembly: ComVisible(false)]

namespace OfficeGit.WordAddin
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

    [ComVisible(true), Guid("13542123-4215-417E-83B1-F2A6FBF28A6D"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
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

    [ComVisible(true), Guid("DFDDDBFB-716E-406D-9796-3E674B3B5052"), ProgId("OfficeGit.WordAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonCallbacks
    {
        private const string PaneProgId = "OfficeGit.WordAddin.HistoryPane";
        private readonly Dictionary<object, Tuple<_CustomTaskPane, HistoryPaneControl>> panes =
            new Dictionary<object, Tuple<_CustomTaskPane, HistoryPaneControl>>();
        private Timer windowMonitor;
        private dynamic word;
        private ICTPFactory factory;

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom) { word = application; }
        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void CTPFactoryAvailable(ICTPFactory availableFactory) { factory = availableFactory; }

        public string GetCustomUI(string ribbonId)
        {
            if (!string.Equals(ribbonId, "Microsoft.Word.Document", StringComparison.Ordinal)) return null;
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
                if (factory == null || word == null) throw new InvalidOperationException("Word 尚未提供任务窗格服务。");
                object window = word.ActiveWindow;
                if (window == null) throw new InvalidOperationException("请先打开文档。");
                Tuple<_CustomTaskPane, HistoryPaneControl> entry;
                if (!panes.TryGetValue(window, out entry))
                {
                    var pane = factory.CreateCTP(PaneProgId, "OfficeGit 提交图", window);
                    try
                    {
                        pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                        pane.DockPositionRestrict = MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange;
                        pane.Width = 410;
                        var history = (HistoryPaneControl)pane.ContentControl;
                        history.Bind(() => ReadDocument(window));
                        entry = Tuple.Create(pane, history);
                        var created = entry;
                        history.Disposed += (sender, args) => ForgetPane(window, created);
                        panes.Add(window, entry);
                        if (windowMonitor == null)
                        {
                            windowMonitor = new Timer { Interval = 1000 };
                            windowMonitor.Tick += CheckClosedWindows;
                        }
                        windowMonitor.Start();
                    }
                    catch
                    {
                        if (panes.TryGetValue(window, out entry))
                        {
                            ForgetPane(window, entry);
                            ReleasePane(entry);
                        }
                        else
                        {
                            try { pane.Delete(); }
                            catch (COMException) { }
                        }
                        throw;
                    }
                }
                entry.Item1.Visible = true;
                entry.Item2.InvokeRibbonAction(action);
            }
            catch (Exception error)
            {
                MessageBox.Show(error.Message, "OfficeGit", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private DocumentState ReadDocument(object paneWindow)
        {
            try
            {
                if (word == null) return new DocumentState { Label = "Word 已断开。" };
                object window = word.ActiveWindow;
                if (!ReferenceEquals(window, paneWindow))
                    return new DocumentState { Label = "请激活此窗格所在的文档窗口。" };
                dynamic document = word.ActiveDocument;
                if (document == null) return new DocumentState { Label = "没有活动文档。" };
                string path = (string)document.FullName;
                bool saved = (bool)document.Saved;
                if (!OfficeGitBridge.IsAbsolutePath(path))
                    return new DocumentState { Label = "请先将文档保存到本地文件系统。" };
                return new DocumentState { Path = path, Saved = saved, Label = Path.GetFileName(path) +
                    (saved ? " · Word 已保存" : " · Word 有未保存修改") };
            }
            catch (Exception error)
            {
                if (!(error is COMException) && !(error is RuntimeBinderException) && !(error is InvalidCastException)) throw;
                return new DocumentState { Label = "暂时无法读取文档状态，请刷新。" };
            }
        }

        private void ForgetPane(object key, Tuple<_CustomTaskPane, HistoryPaneControl> entry)
        {
            Tuple<_CustomTaskPane, HistoryPaneControl> current;
            if (panes.TryGetValue(key, out current) && ReferenceEquals(current, entry)) panes.Remove(key);
            if (panes.Count == 0 && windowMonitor != null) windowMonitor.Stop();
        }

        private void CheckClosedWindows(object sender, EventArgs args)
        {
            if (word == null || panes.Count == 0) return;
            var open = new HashSet<object>();
            try
            {
                dynamic windows = word.Windows;
                int count = (int)windows.Count;
                for (int index = 1; index <= count; index++) open.Add((object)windows[index]);
            }
            catch (COMException) { return; }
            catch (RuntimeBinderException) { return; }
            foreach (var pair in new List<KeyValuePair<object, Tuple<_CustomTaskPane, HistoryPaneControl>>>(panes))
            {
                if (open.Contains(pair.Key)) continue;
                ForgetPane(pair.Key, pair.Value);
                ReleasePane(pair.Value);
            }
        }

        private static void ReleasePane(Tuple<_CustomTaskPane, HistoryPaneControl> entry)
        {
            try { entry.Item2.Dispose(); }
            finally
            {
                try { entry.Item1.Delete(); }
                catch (COMException) { }
            }
        }

        private void Disconnect()
        {
            word = null;
            factory = null;
            if (windowMonitor != null)
            {
                windowMonitor.Dispose();
                windowMonitor = null;
            }
            var closing = new List<Tuple<_CustomTaskPane, HistoryPaneControl>>(panes.Values);
            panes.Clear();
            foreach (var entry in closing) ReleasePane(entry);
        }
    }
}
