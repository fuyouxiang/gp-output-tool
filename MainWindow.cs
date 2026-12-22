#if WINDOWS
using System.Diagnostics;
namespace GpOutput;

internal sealed class MainWindow : Form
{
    static readonly Color Navy = Color.FromArgb(21, 49, 67), Teal = Color.FromArgb(12, 108, 101), Paper = Color.FromArgb(244, 248, 250);
    static Color Hex(string hex) => ColorTranslator.FromHtml("#" + hex);
    readonly Button pick = ActionButton("选择 GP 表", true), sample = ActionButton("参考样表…"), clear = ActionButton("移除样表"),
        save = ActionButton("导出产出表", true), open = ActionButton("打开结果"), edit = ActionButton("人员校对"), holidays = ActionButton("调整工作日");
    readonly Label caption = LabelFor("选择或拖入 GP 排班表", 13, true), source = LabelFor("支持 .xlsx 文件。A 列为姓名，B 列起为整月日期。"),
        foot = LabelFor("数据只在本机处理，源文件保持不变。"), notice = LabelFor("选填同月样表，可补充没有排班的人员项目。");
    readonly TextBox filter = new() { Width = 194, PlaceholderText = "搜索姓名、项目或行号", Margin = new(0, 6, 12, 0) };
    readonly CheckBox zeroAtSix = new() { AutoSize = true, Margin = new(13, 8, 0, 0), Text = "离职截止 18:00 按 0 计（默认 1）" };
    readonly TabControl tabs = new() { Dock = DockStyle.Fill, Margin = new(0, 4, 0, 4), Padding = new(18, 6) };
    readonly TabPage preview = new("人员与项目"), checks = new("核对提示");
    readonly TextBox messages = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, BackColor = Color.White, BorderStyle = BorderStyle.None };
    readonly DataGridView table = new()
    {
        Dock = DockStyle.Fill,
        ReadOnly = true,
        RowHeadersVisible = false,
        BackgroundColor = Color.White,
        BorderStyle = BorderStyle.None,
        AllowUserToResizeRows = false,
        AllowUserToAddRows = false,
        AllowUserToDeleteRows = false,
        EnableHeadersVisualStyles = false,
        SelectionMode = DataGridViewSelectionMode.FullRowSelect,
        MultiSelect = false,
        CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
        GridColor = Color.FromArgb(230, 236, 240),
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
        ColumnHeadersHeight = 37,
        ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
    };
    string? gp, reference, saved;
    Result? result;
    bool busy;
    readonly HashSet<int> corrected = new();
    static Label LabelFor(string text, float size = 10, bool strong = false) => new()
    {
        Text = text,
        AutoEllipsis = true,
        Dock = DockStyle.Fill,
        TextAlign = ContentAlignment.MiddleLeft,
        ForeColor = Navy,
        Margin = Padding.Empty,
        Font = new Font("Microsoft YaHei UI", size, strong ? FontStyle.Bold : FontStyle.Regular)
    };
    static Button ActionButton(string text, bool main = false) => new()
    {
        Text = text,
        Height = 36,
        Width = main ? 132 : 112,
        Margin = new(0, 1, 8, 1),
        Cursor = Cursors.Hand,
        FlatStyle = FlatStyle.Flat,
        FlatAppearance = { BorderSize = main ? 0 : 1, BorderColor = Color.FromArgb(194, 209, 218) },
        BackColor = main ? Teal : Color.White,
        ForeColor = main ? Color.White : Navy,
        UseVisualStyleBackColor = false
    };
    static FlowLayoutPanel Strip(params Control[] controls)
    {
        var panel = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
        panel.Controls.AddRange(controls); return panel;
    }
    public MainWindow(string? path = null)
    {
        Text = $"GP 产出助手    v{Application.ProductVersion.Split('+')[0]}";
        Font = new Font("Microsoft YaHei UI", 10); AutoScaleMode = AutoScaleMode.Dpi; AutoScaleDimensions = new SizeF(96, 96);
        BackColor = Paper; ForeColor = Navy; StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(1060, 710); MinimumSize = new Size(920, 605);
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(22, 10, 22, 14), RowCount = 9 };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (int height in new[] { 50, 45, 30, 33, 42, 0, 30, 44, 24 }) root.RowStyles.Add(new RowStyle(height == 0 ? SizeType.Percent : SizeType.Absolute, height == 0 ? 100 : height));
        Controls.Add(root);
        root.Controls.Add(caption, 0, 0); root.Controls.Add(Strip(pick, sample, clear), 0, 1); root.Controls.Add(source, 0, 2);
        notice.ForeColor = Color.FromArgb(147, 79, 10); root.Controls.Add(notice, 0, 3);
        root.Controls.Add(Strip(filter, edit, holidays, zeroAtSix), 0, 4);
        table.ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle { BackColor = Color.FromArgb(226, 236, 242), ForeColor = Navy, Alignment = DataGridViewContentAlignment.MiddleCenter };
        table.DefaultCellStyle = new DataGridViewCellStyle { Alignment = DataGridViewContentAlignment.MiddleCenter, SelectionBackColor = Hex("D6E9F5"), SelectionForeColor = Navy, ForeColor = Navy };
        table.RowTemplate.Height = 32;
        foreach (var (label, width) in new (string, int)[] { ("GP 行", 65), ("姓名", 120), ("项目", 178), ("内部产出", 88), ("应出勤", 80), ("加班", 58), ("入职日", 70), ("离职日", 70), ("截止时间", 94), ("状态", 91) })
            table.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = label, FillWeight = width, MinimumWidth = 46, SortMode = DataGridViewColumnSortMode.NotSortable });
        preview.Controls.Add(table); checks.Padding = new Padding(16); checks.BackColor = Color.White; checks.Controls.Add(messages);
        tabs.TabPages.AddRange([preview, checks]); root.Controls.Add(tabs, 0, 5);
        root.Controls.Add(LabelFor("双击可校对入离职和试用期。同一人的应出勤只显示在首行。外派加班计入应出勤。", 9), 0, 6);
        root.Controls.Add(Strip(save, open), 0, 7); root.Controls.Add(foot, 0, 8);
        pick.Click += async (_, _) => await Choose(false); sample.Click += async (_, _) => await Choose(true);
        clear.Click += async (_, _) => { if (gp != null) await LoadFiles(gp, null); };
        filter.TextChanged += (_, _) => FillGrid(); holidays.Click += (_, _) => Calendar(); edit.Click += (_, _) => EditSelected();
        zeroAtSix.CheckedChanged += (_, _) => { if (!busy && result != null) RefreshResult(result.Input); };
        table.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0) EditSelected(); };
        save.Click += async (_, _) => await SaveFile(); open.Click += (_, _) => OpenResult();
        AllowDrop = true;
        DragEnter += (_, e) => e.Effect = !busy && e.Data?.GetData(DataFormats.FileDrop) is string[] { Length: 1 } f && f[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ? DragDropEffects.Copy : DragDropEffects.None;
        DragDrop += async (_, e) => { if (!busy && e.Data?.GetData(DataFormats.FileDrop) is string[] { Length: 1 } f) await LoadFiles(f[0], null); };
        FormClosing += (_, e) => { if (busy) e.Cancel = true; };
        if (path != null) Shown += async (_, _) => await LoadFiles(path, null);
        EnableActions(false);
    }
    void EnableActions(bool isBusy)
    {
        busy = isBusy; UseWaitCursor = isBusy;
        pick.Enabled = !busy;
        zeroAtSix.Enabled = sample.Enabled = filter.Enabled = edit.Enabled = holidays.Enabled = save.Enabled = !busy && result != null;
        open.Enabled = !busy && saved != null; clear.Visible = reference != null; clear.Enabled = !busy;
    }
    void Error(string text) => MessageBox.Show(this, text, "GP 产出助手", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    async Task Choose(bool isSample)
    {
        using var dlg = new OpenFileDialog { Filter = "Excel 工作簿 (*.xlsx)|*.xlsx", Title = isSample ? "选择同月产出样表，仅辅助识别无排班项目" : "选择 GP 排班表" };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        await LoadFiles(isSample ? gp! : dlg.FileName, isSample ? dlg.FileName : null);
    }
    async Task LoadFiles(string file, string? samplePath)
    {
        EnableActions(true); foot.Text = "正在检查工作表和排班记录…";
        try
        {
            var model = await Task.Run(() => ExcelInput.Read(file, samplePath));
            if (gp == file && result != null && result.Input.Month == model.Month)
            {
                // A change of reference sheet must keep manual corrections for the same GP.
                if (reference != samplePath)
                {
                    Array.Copy(result.Input.Rest, model.Rest, model.Rest.Length);
                    foreach (var p in model.People)
                    {
                        var old = result.Input.People.Find(q => q.Row == p.Row && q.Name == p.Name);
                        if (old == null || !corrected.Contains(p.Row)) continue;
                        p.Start = old.Start; p.End = old.End; p.Cutoff = old.Cutoff; p.Probation = old.Probation; p.PriorHire = old.PriorHire;
                        if (!p.HasProject && old.Fallback.Text.Length > 0) p.Fallback = old.Fallback;
                    }
                }
                else corrected.Clear();
            }
            else corrected.Clear();
            gp = file; reference = samplePath; filter.Clear(); RefreshResult(model); tabs.SelectedTab = preview;
        }
        catch (Exception ex) { foot.Text = "读取失败。请核对所选文件。"; Error(ex.Message); }
        finally { EnableActions(false); }
    }
    void RefreshResult(Schedule model)
    {
        model.ZeroAtSix = zeroAtSix.Checked;
        result = Rules.Calculate(model); saved = null; open.Enabled = false;
        source.Text = $"排班表    {Path.GetFileName(gp)}   /   {model.Sheet}        参考样表    {(reference == null ? "未选择" : Path.GetFileName(reference))}";
        caption.Text = result.Caption;
        notice.Text = result.Warnings.Count > 0 ? result.Warnings[0] : "可以导出。请核对工作日、入离职和加班情况。";
        checks.Text = $"核对提示（{result.Warnings.Count}）";
        messages.Text = result.Warnings.Count == 0 ? "没有待核对的提示。" : string.Join("\r\n\r\n", result.Warnings.Select((t, i) => $"{i + 1}.  {t}"));
        foot.Text = "导出时请选择新的文件名。修改人员或日历后，需重新导出。";
        FillGrid();
    }
    void FillGrid()
    {
        if (result == null) return;
        table.SuspendLayout(); table.Rows.Clear(); string key = filter.Text.Trim();
        foreach (var g in result.Groups)
        {
            var p = g.Person;
            if (!p.Name.Contains(key, StringComparison.OrdinalIgnoreCase) && !g.Items.Any(x => x.Project.Text.Contains(key, StringComparison.OrdinalIgnoreCase) || x.Row.ToString() == key)) continue;
            bool first = true;
            foreach (var l in g.Items)
            {
                string state = p.End != null ? "离职" : l.External ? "外派" : p.Start != 0 ? "新入职" : Rules.Training(l.Project.Text) ? l.Project.Text : p.Probation ? "试用期" : "在岗";
                int ix = table.Rows.Add(l.Row, p.Name, l.Project.Text, l.Total.ToString("0.#"), first ? g.Attendance?.ToString() ?? "待确认" : "", l.Overtime,
                    p.Start == 0 ? "" : p.Start?.ToString() ?? "待确认", p.End?.ToString() ?? "", p.Cutoff, state);
                var row = table.Rows[ix]; row.Tag = p; row.Cells[2].Style.BackColor = Hex(l.Project.Fill);
                row.Cells[9].Style.BackColor = Hex(l.NameFill == Rules.Red ? "FFD9D7" : l.NameFill);
                if (g.Attendance == null) row.Cells[4].Style.BackColor = Hex("FFE8B9"); first = false;
            }
        }
        table.ResumeLayout();
    }
    Form Dialog(string title, int height) => new()
    {
        Text = title,
        StartPosition = FormStartPosition.CenterParent,
        FormBorderStyle = FormBorderStyle.FixedDialog,
        Font = Font,
        AutoScaleMode = AutoScaleMode.Dpi,
        AutoScaleDimensions = new SizeF(96, 96),
        ClientSize = new Size(538, height),
        BackColor = Paper,
        MinimizeBox = false,
        MaximizeBox = false,
        ShowInTaskbar = false
    };
    static Button Confirm(Form dlg, int y)
    {
        var ok = ActionButton("应用调整", true); var cancel = ActionButton("取消");
        ok.Location = new Point(380, y); cancel.Location = new Point(255, y); cancel.DialogResult = DialogResult.Cancel;
        dlg.Controls.AddRange([ok, cancel]); dlg.AcceptButton = ok; dlg.CancelButton = cancel; return ok;
    }
    void Calendar()
    {
        if (busy || result == null) return;
        var s = result.Input;
        using var dlg = Dialog($"{s.Month:yyyy年M月} 工作日", 414);
        var hint = LabelFor("勾选休息日。休息日有项目时，按加班计算。", 10, true);
        hint.Dock = DockStyle.None; hint.SetBounds(20, 12, 494, 34); dlg.Controls.Add(hint);
        string[] week = ["一", "二", "三", "四", "五", "六", "日"];
        var toggles = new CheckBox[s.Length + 1];
        for (int i = 0; i < 7; i++) { var t = LabelFor("周" + week[i]); t.Dock = DockStyle.None; t.SetBounds(33 + 69 * i, 54, 65, 26); dlg.Controls.Add(t); }
        foreach (int d in s.Dates)
        {
            int k = ((int)s.Month.DayOfWeek + 6) % 7 + d - 1;
            var c = new CheckBox
            {
                Appearance = Appearance.Button,
                Text = d.ToString(),
                TextAlign = ContentAlignment.MiddleCenter,
                FlatStyle = FlatStyle.Flat,
                FlatAppearance = { CheckedBackColor = Hex("FFDDBA"), BorderColor = Hex("CBD9DF") },
                BackColor = Color.White,
                Checked = s.Rest[d]
            };
            c.SetBounds(26 + 69 * (k % 7), 87 + 43 * (k / 7), 59, 36); dlg.Controls.Add(c); toggles[d] = c;
        }
        Confirm(dlg, 360).Click += (_, _) => { foreach (int d in s.Dates) s.Rest[d] = toggles[d].Checked; dlg.DialogResult = DialogResult.OK; };
        if (dlg.ShowDialog(this) == DialogResult.OK) RefreshResult(s);
    }
    void EditSelected()
    {
        if (busy || result == null) return;
        if (table.CurrentRow?.Tag is not Employee p) { Error("请先选中人员。"); return; }
        using var dlg = Dialog($"GP 第 {p.Row} 行   {p.Name}", 434);
        int n = result.Input.Length;
        void Field(string label, Control control, int y)
        {
            var t = LabelFor(label); t.Dock = DockStyle.None; t.SetBounds(25, y, 150, 30); control.SetBounds(180, y, 328, 30); dlg.Controls.AddRange([t, control]);
        }
        ComboBox DayChoice(string initial)
        {
            var box = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            box.Items.Add(initial);
            foreach (int d in result.Input.Dates) box.Items.Add($"{d} 日");
            return box;
        }
        var start = DayChoice("本月之前已入职"); start.Items.Add("本月入职，日期未知"); start.SelectedIndex = p.Start ?? n + 1;
        var end = DayChoice("本月未离职"); end.SelectedIndex = p.End ?? 0;
        var cutoff = new TextBox { Text = p.Cutoff, PlaceholderText = "例 12:00 或 18:00", Enabled = p.End != null };
        end.SelectedIndexChanged += (_, _) => cutoff.Enabled = end.SelectedIndex > 0;
        var trial = new CheckBox { Text = "入职未满三个月", Checked = p.Probation };
        var project = new TextBox { Text = p.Fallback.Text, Enabled = !p.HasProject, PlaceholderText = p.HasProject ? "已有项目，以 GP 为准" : "只在无项目排班时补填" };
        var prior = new TextBox { Text = p.PriorHire?.ToString("yyyy-MM-dd") ?? "", PlaceholderText = "可选，按月初判断，如 2026-10-12" };
        var month = result.Input.Month;
        DateTime? History()
        {
            if (!prior.Enabled || !DateTime.TryParseExact(prior.Text.Trim(), ["yyyy-M-d", "yyyy/M/d"],
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var date)) return null;
            return date < month ? date : null;
        }
        void UpdateTrial()
        {
            prior.Enabled = start.SelectedIndex == 0;
            trial.Enabled = prior.Enabled && prior.Text.Trim() == "";
            trial.Checked = !prior.Enabled || (History() is DateTime hire ? Rules.InTrial(hire, month) : p.Probation);
        }
        prior.TextChanged += (_, _) => UpdateTrial();
        start.SelectedIndexChanged += (_, _) => UpdateTrial();
        UpdateTrial();
        Field("入职日", start, 20); Field("离职日", end, 70); Field("薪资截止", cutoff, 120); Field("历史入职日期", prior, 170); Field("试用期", trial, 218); Field("缺排班项目", project, 268);
        var note = LabelFor("校对只对本次导出生效。需要修改每日排班时，请更新 GP 后重新载入。", 9); note.Dock = DockStyle.None; note.SetBounds(24, 309, 489, 50); dlg.Controls.Add(note);
        Confirm(dlg, 374).Click += (_, _) =>
        {
            int? a = start.SelectedIndex > n ? null : start.SelectedIndex, b = end.SelectedIndex == 0 ? null : end.SelectedIndex;
            string time = b == null ? "" : Rules.ParseTime(cutoff.Text);
            if (a > b || b != null && cutoff.Text.Trim() != "" && time == "") { MessageBox.Show(dlg, "请检查入离职日期和截止时间。"); return; }
            if (prior.Enabled && prior.Text.Trim() != "" && History() == null) { MessageBox.Show(dlg, "历史入职日期须早于本月，格式为年-月-日。"); return; }
            corrected.Add(p.Row);
            p.Start = a; p.End = b; p.Cutoff = time; p.Probation = trial.Checked; p.PriorHire = History();
            string key = project.Text.Trim();
            if (!p.HasProject && p.Fallback.Text != key)
                p.Fallback = result.Lines.FirstOrDefault(l => l.Project.Text == key)?.Project ?? new Entry(key);
            dlg.DialogResult = DialogResult.OK;
        };
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            RefreshResult(result.Input);
            foreach (DataGridViewRow r in table.Rows) if (ReferenceEquals(r.Tag, p)) { table.CurrentCell = r.Cells[1]; break; }
        }
    }
    async Task SaveFile()
    {
        if (result == null || gp == null) return;
        using var dlg = new SaveFileDialog
        {
            Title = "导出产出表",
            Filter = "Excel 工作簿 (*.xlsx)|*.xlsx",
            OverwritePrompt = true,
            InitialDirectory = Path.GetDirectoryName(gp),
            FileName = $"产出_{result.Input.Month:yyyy-MM}.xlsx"
        };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        if (new[] { gp, reference }.Any(p => p != null && Path.GetFullPath(p).Equals(Path.GetFullPath(dlg.FileName), StringComparison.OrdinalIgnoreCase))) { Error("不能覆盖 GP 或参考样表。请选择新文件名。"); return; }
        EnableActions(true); foot.Text = "正在生成并验证 Excel 文件…";
        try { string dest = dlg.FileName; await Task.Run(() => ExcelOutput.Save(result, dest, true)); saved = dest; foot.Text = $"已保存    {dest}"; }
        catch (Exception ex) { foot.Text = "保存失败。请确保目标文件未被占用。"; Error(ex.Message); }
        finally { EnableActions(false); }
    }
    void OpenResult()
    {
        if (saved == null) return;
        try { Process.Start(new ProcessStartInfo(saved) { UseShellExecute = true }); }
        catch (Exception ex) { Error("文件已保存。请在 Excel 或 WPS 中打开。\n" + ex.Message); }
    }
    internal static void SmokeTest(string file, string sampleFile, int count)
    {
        using var form = new MainWindow(); form.Show(); Application.DoEvents();
        form.gp = file; form.reference = sampleFile; form.RefreshResult(ExcelInput.Read(file, sampleFile)); form.EnableActions(false);
        if (form.table.Rows.Count != count || !form.save.Enabled || !form.save.Visible || form.save.Bottom > form.save.Parent!.ClientSize.Height) throw new Exception("Window preview or export button failed.");
        decimal initial = form.result!.Total;
        form.zeroAtSix.Checked = true;
        if (form.result.Total != initial - 1) throw new Exception("Departure option failed.");
        form.zeroAtSix.Checked = false;
        form.filter.Text = "示例甲"; Application.DoEvents();
        if (form.table.Rows.Count != 1) throw new Exception("Window filter failed.");
        form.filter.Clear(); form.tabs.SelectedTab = form.checks; Application.DoEvents();
        if (form.messages.TextLength == 0) throw new Exception("Window review failed.");
        form.Close();
    }
}
#endif
