using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.CSharp.RuntimeBinder;

[assembly: ComVisible(false)]

namespace OfficeGit.ExcelAddin
{
    [ComVisible(true), Guid("000C0612-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, ext_ConnectMode connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(ext_DisconnectMode removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    public enum ext_ConnectMode { ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2, ext_cm_CommandLine = 3, ext_cm_Solution = 4, ext_cm_UISetup = 5 }
    public enum ext_DisconnectMode { ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1, ext_dm_UISetupComplete = 2, ext_dm_SolutionClosed = 3 }

    [ComVisible(true), Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonId);
    }

    [ComVisible(true), Guid("000C033E-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface ICustomTaskPaneConsumer
    {
        [DispId(1)] void CTPFactoryAvailable([In, MarshalAs(UnmanagedType.Interface)] ICTPFactory factory);
    }

    [ComImport, Guid("000C033D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ICTPFactory
    {
        [return: MarshalAs(UnmanagedType.IDispatch)]
        object CreateCTP([In, MarshalAs(UnmanagedType.BStr)] string progId,
            [In, MarshalAs(UnmanagedType.BStr)] string title, [In, Optional, MarshalAs(UnmanagedType.IDispatch)] object parent);
    }

    [ComVisible(true), Guid("7CF11789-EC2B-4CB0-B3DD-809A9139836F"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void OnCommit([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(2)] void OnHistory([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void OnRefresh([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("F16353FF-8A03-4C21-A218-E010166DF78A"), ProgId("OfficeGit.ExcelAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonCallbacks
    {
        private const string PaneProgId = "OfficeGit.ExcelAddin.HistoryPane";
        private readonly Dictionary<int, object> panes = new Dictionary<int, object>();
        private dynamic excel;
        private ICTPFactory factory;

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom) { excel = application; }
        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) { Disconnect(); }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void CTPFactoryAvailable(ICTPFactory availableFactory) { factory = availableFactory; }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui""><ribbon><tabs>
  <tab id=""OfficeGitTab"" label=""OfficeGit""><group id=""OfficeGitGroup"" label=""版本管理"">
    <button id=""OfficeGitCommit"" label=""提交版本"" onAction=""OnCommit"" />
    <button id=""OfficeGitHistory"" label=""提交历史"" onAction=""OnHistory"" />
    <button id=""OfficeGitRefresh"" label=""状态刷新"" onAction=""OnRefresh"" />
  </group></tab>
</tabs></ribbon></customUI>";
        }

        public void OnCommit(object control) { ShowPane(true); }
        public void OnHistory(object control) { ShowPane(false); }
        public void OnRefresh(object control) { ShowPane(false); }

        private async void ShowPane(bool focusMessage)
        {
            try
            {
                if (factory == null || excel == null) throw new InvalidOperationException("Excel 尚未提供任务窗格服务。");
                object window = excel.ActiveWindow;
                if (window == null) throw new InvalidOperationException("请先打开工作簿。");
                int windowId = (int)((dynamic)window).Hwnd;
                if (panes.ContainsKey(windowId))
                {
                    try { object content = ((dynamic)panes[windowId]).ContentControl; }
                    catch (COMException) { panes.Remove(windowId); }
                }
                if (!panes.ContainsKey(windowId))
                {
                    dynamic created = factory.CreateCTP(PaneProgId, "OfficeGit 提交历史", window);
                    panes.Add(windowId, created);
                    created.Width = 410;
                }
                dynamic pane = panes[windowId];
                var history = (HistoryPaneControl)pane.ContentControl;
                history.Bind(() => ReadWorkbook(windowId));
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
            foreach (dynamic pane in panes.Values)
            {
                try { pane.Delete(); }
                catch (COMException) { }
            }
            panes.Clear();
        }
    }
}
