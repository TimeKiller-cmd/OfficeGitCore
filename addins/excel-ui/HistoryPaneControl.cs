using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeGit.ExcelAddin
{
    [ComVisible(true), Guid("64ADE92C-2304-466E-8A27-0B6A5954990F")]
    [ProgId("OfficeGit.ExcelAddin.HistoryPane"), ClassInterface(ClassInterfaceType.AutoDispatch)]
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
        internal Action OpenGraph { get; set; }
        private Func<WorkbookState> readWorkbook;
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
            graph.Click += (sender, args) => { if (OpenGraph != null) OpenGraph(); };
        }

        internal void Bind(Func<WorkbookState> reader) { readWorkbook = reader; }
        internal void FocusMessage() { message.Focus(); }

        internal async Task RefreshAsync(bool submit)
        {
            if (busy || IsDisposed || readWorkbook == null) return;
            busy = true;
            bool committed = false;
            refresh.Enabled = commit.Enabled = message.Enabled = false;
            try
            {
                var workbook = readWorkbook();
                if (!string.Equals(displayedPath, workbook.Path, StringComparison.Ordinal))
                {
                    displayedPath = workbook.Path;
                    history.Items.Clear();
                    message.Clear();
                    tracked = false;
                    branch.Text = "当前分支：—";
                    graph.Enabled = false;
                    submit = false;
                }
                state.Text = workbook.Label;
                if (workbook.Path == null) return;
                if (submit && !workbook.Saved) throw new InvalidOperationException("请先在 Excel 中保存工作簿。");
                string description = message.Text.Trim();
                if (submit && (description.Length == 0 || description.StartsWith("--", StringComparison.Ordinal) || description.IndexOf('\0') >= 0))
                    throw new InvalidOperationException("请填写提交说明，且不要以两个短横线开头。");
                state.Text += "\r\n正在读取 OfficeGit 状态…";
                var status = await bridge.StatusAsync(workbook.Path);
                if (!IsCurrent(workbook)) return;
                tracked = status["documentId"] != null;
                if (submit && tracked)
                {
                    if (!readWorkbook().Saved) throw new InvalidOperationException("请先在 Excel 中保存工作簿。");
                    await bridge.CommitAsync(workbook.Path, description, (string)status["head"]);
                    committed = true;
                    if (!IsCurrent(workbook)) return;
                    message.Clear();
                    status = await bridge.StatusAsync(workbook.Path);
                    if (!IsCurrent(workbook)) return;
                }
                var log = tracked ? await bridge.LogAsync(workbook.Path) : null;
                if (!IsCurrent(workbook)) return;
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
                var current = readWorkbook();
                object branchName;
                branch.Text = "当前分支：" + (!tracked ? "未登记" :
                    (status.TryGetValue("branch", out branchName) ? branchName as string : null) ?? "未提供");
                graph.Enabled = tracked && OpenGraph != null;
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

        private bool IsCurrent(WorkbookState workbook)
        {
            if (IsDisposed) return false;
            if (string.Equals(workbook.Path, readWorkbook().Path, StringComparison.Ordinal)) return true;
            tracked = false;
            branch.Text = "当前分支：—";
            graph.Enabled = false;
            history.Items.Clear();
            message.Clear();
            state.Text = "活动工作簿已切换，请刷新。";
            return false;
        }
    }

    internal sealed class WorkbookState
    {
        internal string Path;
        internal string Label;
        internal bool Saved;
    }
}
