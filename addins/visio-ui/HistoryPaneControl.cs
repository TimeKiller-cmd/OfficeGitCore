using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace OfficeGit.VisioAddin
{
    public sealed class HistoryPaneControl : UserControl
    {
        private readonly OfficeGitBridge bridge = new OfficeGitBridge();
        private readonly Label state = new Label { Dock = DockStyle.Fill, AutoEllipsis = true };
        private readonly ListView history = new ListView { Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true };
        private readonly TextBox message = new TextBox { Dock = DockStyle.Fill, MaxLength = 2000 };
        private readonly Button commit = new Button { Text = "提交版本", AutoSize = true, Enabled = false };
        private readonly Button refresh = new Button { Text = "刷新", AutoSize = true };
        private readonly Label branch = new Label { Text = "当前分支：—", Dock = DockStyle.Fill, AutoEllipsis = true };
        private readonly Button graph = new Button { Text = "完整提交图", AutoSize = true, Enabled = false };
        private Control web;
        private ServeHost host;
        private Uri url;
        private string webPath;
        private string pending;
        private bool routing;
        private TaskCompletionSource<bool> loaded;
        private Func<DrawingState> readDrawing;
        private string displayedPath;
        private bool tracked;
        private bool busy;

        public HistoryPaneControl()
        {
            BackColor = SystemInformation.HighContrast ? SystemColors.Control : Color.FromArgb(244, 244, 244);
            ForeColor = SystemInformation.HighContrast ? SystemColors.ControlText : Color.FromArgb(22, 22, 22);
            if (!SystemInformation.HighContrast)
            {
                branch.BackColor = Color.FromArgb(222, 235, 255);
                branch.ForeColor = Color.FromArgb(0, 45, 156);
                history.BackColor = Color.White;
                commit.FlatStyle = FlatStyle.Flat;
                commit.BackColor = Color.FromArgb(15, 98, 254);
                commit.ForeColor = Color.White;
            }
            branch.Padding = new Padding(8, 0, 8, 0);
            branch.TextAlign = ContentAlignment.MiddleLeft;
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(8), ColumnCount = 1, RowCount = 7 };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            history.Columns.Add("版本", 76);
            history.Columns.Add("时间", 130);
            history.Columns.Add("说明", 170);
            history.ShowItemToolTips = true;
            var buttons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
            buttons.Controls.Add(commit);
            buttons.Controls.Add(refresh);
            layout.Controls.Add(state, 0, 0);
            layout.Controls.Add(branch, 0, 1);
            layout.Controls.Add(graph, 0, 2);
            layout.Controls.Add(history, 0, 3);
            layout.Controls.Add(new Label { Text = "提交说明", AutoSize = true }, 0, 4);
            layout.Controls.Add(message, 0, 5);
            layout.Controls.Add(buttons, 0, 6);
            Controls.Add(layout);
            MinimumSize = new Size(210, 170);
            refresh.Click += async (sender, args) => await RefreshAsync(false);
            commit.Click += async (sender, args) => await RefreshAsync(true);
            graph.Click += (sender, args) => InvokeRibbonAction("history");
        }

        private IntPtr anchorHandle;

        protected override CreateParams CreateParams
        {
            get
            {
                var parameters = base.CreateParams;
                if (anchorHandle != IntPtr.Zero) parameters.Parent = anchorHandle;
                return parameters;
            }
        }

        internal void Attach(IntPtr handle)
        {
            anchorHandle = handle;
            CreateControl();
        }

        internal void Bind(Func<DrawingState> reader) { readDrawing = reader; }
        public async void InvokeRibbonAction(string action)
        {
            switch (action)
            {
                case "commit": case "history": case "compare-latest":
                case "new-branch": case "switch-branch": case "delete-branch":
                case "preview": case "save-copy": case "restore":
                case "add": case "refresh": case "pull": case "push": case "remote": case "settings": break;
                default: return;
            }
            pending = action;
            if (routing || IsDisposed || readDrawing == null) return;
            routing = true;
            try
            {
                while (!IsDisposed && pending != null)
                {
                    action = pending;
                    pending = null;
                    var drawing = readDrawing();
                    try
                    {
                        if (drawing.Path != null && !Equals(AppDomain.CurrentDomain.GetData("OfficeGit.DisableWebView2"), true))
                        {
                            await EnsureWebAsync(drawing.Path);
                            if (IsDisposed) return;
                            if (!string.Equals(readDrawing().Path, drawing.Path, StringComparison.OrdinalIgnoreCase))
                            {
                                CloseWeb();
                                continue;
                            }
                            if (await ExecuteAsync("window.officeGitRibbonAction('" + action + "')") != "true")
                                throw new InvalidOperationException("提交图接口不可用。");
                            if (!IsDisposed) web.Focus();
                            continue;
                        }
                        CloseWeb();
                    }
                    catch (Exception)
                    {
                        if (IsDisposed) return;
                        CloseWeb();
                    }
                    await RefreshAsync(false);
                    if (IsDisposed) return;
                    if (action == "commit") message.Focus();
                    else if (action == "settings") state.Text = "使用 OFFICEGIT_BIN 或 PATH 配置 OfficeGit CLI。";
                    else if (action == "history" || action == "refresh") history.Focus();
                    else state.Text = "此操作需要嵌入式提交图或 OfficeGit CLI。";
                }
            }
            finally { routing = false; }
        }

        private async Task EnsureWebAsync(string path)
        {
            if (web != null && host != null && host.IsRunning && string.Equals(webPath, path, StringComparison.OrdinalIgnoreCase)) return;
            CloseWeb();
            var type = LoadWebType();
            string workspace = OfficeGitBridge.TryFindWorkspace(path) ?? Path.GetDirectoryName(path);
            web = (Control)Activator.CreateInstance(type);
            web.Dock = DockStyle.Fill;
            var creation = type.GetProperty("CreationProperties");
            if (creation != null)
            {
                var options = Activator.CreateInstance(creation.PropertyType);
                creation.PropertyType.GetProperty("UserDataFolder").SetValue(options,
                    Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeGit", "VisioWebView2"), null);
                creation.SetValue(web, options, null);
            }
            Controls.Add(web);
            var ensure = Array.Find(type.GetMethods(), method => method.Name == "EnsureCoreWebView2Async" && method.GetParameters().Length == 1)
                ?? Array.Find(type.GetMethods(), method => method.Name == "EnsureCoreWebView2Async" && method.GetParameters().Length == 2);
            if (ensure == null) throw new MissingMethodException(type.FullName, "EnsureCoreWebView2Async");
            await WithTimeout((Task)ensure.Invoke(web, new object[ensure.GetParameters().Length]));
            if (IsDisposed) return;
            dynamic core = type.GetProperty("CoreWebView2").GetValue(web, null);
            core.Settings.AreHostObjectsAllowed = false;
            core.Settings.IsWebMessageEnabled = true;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreDefaultContextMenusEnabled = false;
            Hook((object)core, "NewWindowRequested", "BlockNewWindow");
            Hook((object)core, "NavigationStarting", "CheckNavigation");
            Hook((object)core, "NavigationCompleted", "CompleteNavigation");
            Hook((object)core, "WebMessageReceived", "CheckSaved");
            var server = host = new ServeHost(workspace);
            var endpoint = await server.GetGraphUrlAsync(path);
            if (IsDisposed) return;
            url = endpoint;
            loaded = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            core.Navigate(url.AbsoluteUri);
            await WithTimeout(loaded.Task);
            if (IsDisposed) return;
            if (!loaded.Task.Result || await ExecuteAsync(RibbonAdapter) != "true")
                throw new InvalidOperationException("提交图加载失败。");
            if (IsDisposed) return;
            webPath = path;
            web.BringToFront();
        }

        private const string RibbonAdapter = @"(() => {
            const pane = document.getElementById('pane');
            const nativeAction = window.officeGitRibbonAction;
            if (!pane || !document.getElementById('commitGraph') || typeof nativeAction !== 'function') return false;
            window.officeGitRibbonAction = action => {
                pane.classList.remove('is-closed');
                switch (action) {
                    case 'history':
                        document.getElementById('paneScroll')?.scrollTo({top:0});
                        break;
                    case 'add': {
                        const button = document.querySelector('[data-action=add]');
                        if (!button) return false;
                        button.click();
                        break;
                    }
                    case 'commit':
                        document.getElementById('commitCta')?.scrollIntoView({block:'nearest'});
                        void nativeAction('compose');
                        break;
                    case 'remote':
                        void nativeAction('associate');
                        break;
                    default:
                        void nativeAction(action);
                        break;
                }
                return true;
            };
            return true;
        })()";

        private async Task<string> ExecuteAsync(string script)
        {
            var execution = (Task<string>)((dynamic)web).ExecuteScriptAsync(script);
            await WithTimeout(execution);
            return execution.Result;
        }

        private static async Task WithTimeout(Task operation)
        {
            if (await Task.WhenAny(operation, Task.Delay(15000)) != operation)
                throw new TimeoutException("嵌入式提交图响应超时。");
            await operation;
        }

        private static Type LoadWebType()
        {
            var folders = new[] { Path.GetDirectoryName(typeof(HistoryPaneControl).Assembly.Location),
                Path.GetDirectoryName(Application.ExecutablePath),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "root", "Office16"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "root", "Office16") };
            foreach (string folder in folders)
            {
                string core = Path.Combine(folder, "Microsoft.Web.WebView2.Core.dll");
                string forms = Path.Combine(folder, "Microsoft.Web.WebView2.WinForms.dll");
                if (!File.Exists(core) || !File.Exists(forms)) continue;
                Assembly.LoadFrom(core);
                return Assembly.LoadFrom(forms).GetType("Microsoft.Web.WebView2.WinForms.WebView2", true);
            }
            throw new FileNotFoundException("找不到 WebView2 托管程序集。");
        }

        private void Hook(object source, string eventName, string method)
        {
            var member = source.GetType().GetEvent(eventName);
            member.AddEventHandler(source, Delegate.CreateDelegate(member.EventHandlerType, this,
                typeof(HistoryPaneControl).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)));
        }

        private void BlockNewWindow(object sender, EventArgs args) { ((dynamic)args).Handled = true; }
        private void CheckNavigation(object sender, EventArgs args)
        {
            dynamic request = args;
            request.Cancel = url == null || !string.Equals((string)request.Uri, url.AbsoluteUri, StringComparison.Ordinal);
        }
        private void CompleteNavigation(object sender, EventArgs args)
        {
            if (loaded != null) loaded.TrySetResult((bool)((dynamic)args).IsSuccess);
        }

        private void CheckSaved(object sender, EventArgs args)
        {
            const string prefix = "officegit:check-saved:";
            dynamic message = args;
            if (IsDisposed || url == null || webPath == null ||
                !string.Equals((string)message.Source, url.AbsoluteUri, StringComparison.Ordinal)) return;
            try
            {
                var serializer = new JavaScriptSerializer();
                string request = serializer.DeserializeObject((string)message.WebMessageAsJson) as string;
                int id;
                if (request == null || !request.StartsWith(prefix, StringComparison.Ordinal) ||
                    !int.TryParse(request.Substring(prefix.Length), out id) || id <= 0) return;
                var document = readDrawing();
                bool available = string.Equals(document.Path, webPath, StringComparison.OrdinalIgnoreCase);
                ((dynamic)sender).PostWebMessageAsJson(serializer.Serialize(new
                {
                    type = "officegit:saved-result", id, available, saved = available && document.Saved
                }));
            }
            catch (Exception error) { System.Diagnostics.Trace.TraceWarning("OfficeGit Saved check: {0}", error.GetType().Name); }
        }

        private void CloseWeb()
        {
            url = null;
            webPath = null;
            if (loaded != null) loaded.TrySetCanceled();
            loaded = null;
            var view = web;
            var server = host;
            web = null;
            host = null;
            try { if (view != null) view.Dispose(); }
            finally { if (server != null) server.Dispose(); }
        }

        protected override void Dispose(bool disposing)
        {
            try { if (disposing) CloseWeb(); }
            finally { base.Dispose(disposing); }
        }

        internal async Task RefreshAsync(bool submit)
        {
            if (busy || IsDisposed || readDrawing == null) return;
            busy = true;
            bool committed = false;
            refresh.Enabled = commit.Enabled = message.Enabled = false;
            try
            {
                var drawing = readDrawing();
                if (!string.Equals(displayedPath, drawing.Path, StringComparison.Ordinal))
                {
                    displayedPath = drawing.Path;
                    history.Items.Clear();
                    message.Clear();
                    tracked = false;
                    branch.Text = "当前分支：—";
                    graph.Enabled = false;
                    submit = false;
                }
                state.Text = drawing.Label;
                if (drawing.Path == null) return;
                if (submit && !drawing.Saved) throw new InvalidOperationException("请先在 Visio 中保存绘图文档。");
                string description = message.Text.Trim();
                if (submit && (description.Length == 0 || description.StartsWith("--", StringComparison.Ordinal) || description.IndexOf('\0') >= 0))
                    throw new InvalidOperationException("请填写提交说明，且不要以两个短横线开头。");
                state.Text += "\r\n正在读取 OfficeGit 状态…";
                var status = await bridge.StatusAsync(drawing.Path);
                if (!IsCurrent(drawing)) return;
                tracked = status["documentId"] != null;
                if (submit && tracked)
                {
                    if (!readDrawing().Saved) throw new InvalidOperationException("请先在 Visio 中保存绘图文档。");
                    await bridge.CommitAsync(drawing.Path, description, (string)status["head"]);
                    committed = true;
                    if (!IsCurrent(drawing)) return;
                    message.Clear();
                    status = await bridge.StatusAsync(drawing.Path);
                    if (!IsCurrent(drawing)) return;
                }
                var log = tracked ? await bridge.LogAsync(drawing.Path) : null;
                if (!IsCurrent(drawing)) return;
                history.Items.Clear();
                if (log != null)
                {
                    var revisions = (object[])log["revisions"];
                    for (int index = revisions.Length - 1; index >= 0; index--)
                    {
                        var revision = (Dictionary<string, object>)revisions[index];
                        string id = (string)revision["rev_id"];
                        string time = DateTimeOffset.FromUnixTimeMilliseconds(Convert.ToInt64(revision["timestamp"]))
                            .ToLocalTime().ToString("yyyy-MM-dd HH:mm");
                        string note = (string)revision["message"];
                        var item = new ListViewItem(new[] { id.Substring(0, Math.Min(id.Length, 8)), time, note });
                        item.ToolTipText = id + "\r\n" + note;
                        history.Items.Add(item);
                    }
                }
                var current = readDrawing();
                object branchName;
                branch.Text = "当前分支：" + (!tracked ? "未登记" :
                    (status.TryGetValue("branch", out branchName) ? branchName as string : null) ?? "未提供");
                graph.Enabled = tracked;
                string disk = !tracked ? "未登记" : Equals(status["diskState"], "clean") ? "无变更" : "有变更";
                state.Text = current.Label + "\r\n磁盘：" + disk + (committed ? " · 提交成功" : "");
            }
            catch (Exception error)
            {
                if (!IsDisposed) state.Text = (committed ? "已提交，刷新失败：" : "OfficeGit：") + error.Message;
            }
            finally
            {
                busy = false;
                if (!IsDisposed)
                {
                    refresh.Enabled = message.Enabled = true;
                    commit.Enabled = tracked;
                }
            }
        }

        private bool IsCurrent(DrawingState drawing)
        {
            if (IsDisposed) return false;
            if (string.Equals(drawing.Path, readDrawing().Path, StringComparison.Ordinal)) return true;
            tracked = false;
            branch.Text = "当前分支：—";
            graph.Enabled = false;
            history.Items.Clear();
            message.Clear();
            state.Text = "活动绘图文档已切换，请刷新。";
            return false;
        }
    }

    internal sealed class DrawingState
    {
        internal string Path;
        internal string Label;
        internal bool Saved;
    }
}
