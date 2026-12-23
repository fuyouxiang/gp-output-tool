#if WINDOWS
namespace GpOutput;
internal sealed partial class MainWindow
{
    void Recalculate(Period m)
    {
        m.Update(Rules.Calculate(m.Input));Adopt(new Analysis(months),page==1?m.Label:null);
        foot.Text=$"已重算 {m.Label}，校对仅本次有效。";
    }
    bool Present(Form dlg,string key)
    {
        if(captureDir==null)return dlg.ShowDialog(this)==DialogResult.OK;
        var size=dlg.ClientSize;dlg.FormBorderStyle=FormBorderStyle.None;dlg.ClientSize=size;
        dlg.Show(this);SavePicture(dlg,key);dlg.Close();return false;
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
        if (busy || ActiveMonth is not Period m) return;
        var s = m.Input;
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
        if (Present(dlg,"calendar")) Recalculate(m);
    }
    void EditSelected()
    {
        int i=CurrentRow;
        if (busy || report==null || i<0) return;
        Period? m=null;Employee? employee=null;
        switch(current.Name)
        {
            case "预警中心":
                var issue=report.Issues[i];
                m=months.Single(x=>x.Month==issue.Month);
                if(issue.Code=="change"){Navigate(3,issue.Project);return;}
                if(issue.Row==0){Choose(this.month,m.Label);Calendar();return;}
                employee=m.Input.People.FirstOrDefault(x=>x.Lanes.Any(l=>l.Row==issue.Row));break;
            case "人员月度":
                m=months.Single(x=>x.Label==(string)current.Rows[i][0]!);
                employee=m.Input.People.First(x=>x.Row==(int)current.Rows[i][10]!);break;
            case "人员战斗力":
                var latest=report.Parts.Last(x=>x.Id==report.People[i].Id);
                m=latest.Period;employee=latest.Person;break;
            case "项目时间线":case "逐日产出":
                var part=report.Parts[i];m=part.Period;employee=part.Person;break;
        }
        if (m==null || employee is not Employee p) { Error("没有对应人员，请在 GP 中核实源行后重新导入。"); return; }
        var result=m.Result;
        using var dlg = Dialog($"{m.Label}    GP 第 {p.Row} 行   {p.Name}", 486);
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
        var link=new TextBox { Text=m.Links.GetValueOrDefault(p.Row,""), MaxLength=40,PlaceholderText="留空自动判断。同名同编号跨月合并" };
        Field("跨月关联编号",link,316);
        var note = LabelFor("同月同名人员请用不同编号。校对仅本次有效，修改每日排班请更新 GP 后重新导入。", 9); note.SetBounds(24, 358, 489, 54); dlg.Controls.Add(note);
        Confirm(dlg, 426).Click += (_, _) =>
        {
            int? a = start.SelectedIndex > n ? null : start.SelectedIndex, b = end.SelectedIndex == 0 ? null : end.SelectedIndex;
            string time = b == null ? "" : Rules.ParseTime(cutoff.Text);
            if (a > b || b != null && cutoff.Text.Trim() != "" && time == "") { MessageBox.Show(dlg, "请检查入离职日期和截止时间。"); return; }
            if (prior.Enabled && prior.Text.Trim() != "" && History() == null) { MessageBox.Show(dlg, "历史入职日期须早于本月，格式为年-月-日。"); return; }
            var code=link.Text.Trim();
            if(code!="" && m.Input.People.Any(q=>q.Row!=p.Row && q.Name==p.Name && m.Links.GetValueOrDefault(q.Row)==code))
            { MessageBox.Show(dlg,"同月同名人员不能使用相同的关联编号。"); return; }
            if(code=="")m.Links.Remove(p.Row);else m.Links[p.Row]=code;
            m.Edited.Add(p.Row);
            p.Start = a; p.End = b; p.Cutoff = time; p.Probation = trial.Checked; p.PriorHire = History();
            string key = project.Text.Trim();
            if (!p.HasProject && p.Fallback.Text != key)
                p.Fallback = result.Lines.FirstOrDefault(l => l.Project.Text == key)?.Project ?? new Entry(key);
            dlg.DialogResult = DialogResult.OK;
        };
        if (Present(dlg,"editor"))
        {
            Recalculate(m);
            if(current.Name is "逐日产出" or "项目时间线")
            {
                int row=Array.FindIndex(order,k=>report!.Parts[k].Person==p && report.Parts[k].Period==m);
                if(row>=0)grid.CurrentCell=grid[0,row];
            }
        }
    }
    void ThroughDialog()
    {
        if(ActiveMonth is not Period m)return;
        using var dlg=Dialog($"{m.Label}  分析截止日",206);
        var label=LabelFor("仅影响分析数据。月度产出表仍包含整月。",10,true);label.SetBounds(25,12,490,36);
        var box=Choice(480);box.SetBounds(25,67,480,34);int last=Period.LastProject(m.Result);
        box.Items.Add($"自动识别    ·    {m.Date(last):yyyy-MM-dd}");
        foreach(int d in m.Input.Dates)box.Items.Add(m.Date(d).ToString("yyyy-MM-dd"));
        box.SelectedIndex=m.ManualDate?m.Through:0;dlg.Controls.AddRange([label,box]);
        Confirm(dlg,145).DialogResult=DialogResult.OK;
        if(!Present(dlg,"through"))return;
        m.ManualDate=box.SelectedIndex>0;m.Through=m.ManualDate?box.SelectedIndex:last;Adopt(new Analysis(months),m.Label);
    }
    void RangeDialog()
    {
        if(months.Count==0)return;
        using var dlg=Dialog("筛选日期区间",218);
        var hint=LabelFor(page==2?"含起止日，可跨月。产出管理按整月筛选。":"含起止日，可跨月。各月的分析截止日仍然生效。",10,true);hint.SetBounds(24,16,490,38);dlg.Controls.Add(hint);
        DateTime min=months[0].Month,max=months[^1].Date(months[^1].Input.Length);
        DateTimePicker DateBox(int x,DateTime value)
        {
            var box=new DateTimePicker{Format=DateTimePickerFormat.Custom,CustomFormat="yyyy-MM-dd",MinDate=min,MaxDate=max,Value=value<min?min:value>max?max:value};
            box.SetBounds(x,80,210,34);dlg.Controls.Add(box);return box;
        }
        var to=LabelFor("至");to.SetBounds(256,77,45,30);dlg.Controls.Add(to);
        var q=Criteria();var a=DateBox(25,q.From??min);var b=DateBox(288,q.To??max);
        Confirm(dlg,155).Click+=(_,_)=>{if(a.Value.Date>b.Value.Date){MessageBox.Show(dlg,"开始日期不能晚于结束日期。");return;}dlg.DialogResult=DialogResult.OK;};
        if(!Present(dlg,"range"))return;
        binding=true;Choose(month,"");binding=false;since=a.Value.Date;until=b.Value.Date;dates.Text="已选区间";Render();
    }
    void DetailDialog()
    {
        if(report==null||CurrentRow<0)return;
        var i=report.Issues[CurrentRow];
        using var dlg=Dialog("核对详情",392);
        var title=LabelFor($"{i.Level}    /    {Report.IssueTitle(i.Code)}",13,true);title.SetBounds(22,12,490,42);dlg.Controls.Add(title);
        var where=LabelFor($"{i.Month:yyyy-MM}   ·   {i.Cell}    {i.Name}    {i.Project}");where.SetBounds(22,60,490,32);
        var text=new TextBox{Multiline=true,ReadOnly=true,BorderStyle=BorderStyle.None,BackColor=Color.White,ForeColor=Navy,ScrollBars=ScrollBars.Vertical,
            Text=$"原始内容    {(i.Raw==""?"（空白或汇总项）":i.Raw)}\r\n\r\n影响    {i.Text}\r\n\r\n建议    {(i.Advice==""?"请按 GP 源行核对。":i.Advice)}"};text.SetBounds(24,111,488,192);dlg.Controls.AddRange([where,text]);
        var ok=Confirm(dlg,335);ok.Text="定位与校对";ok.DialogResult=DialogResult.OK;dlg.ActiveControl=ok;
        if(Present(dlg,"detail"))EditSelected();
    }
    readonly TextBox words=new(){Multiline=true,AcceptsReturn=true,ScrollBars=ScrollBars.Vertical,BorderStyle=BorderStyle.FixedSingle};
    readonly TextBox matches=new(){ReadOnly=true,Multiline=true,BorderStyle=BorderStyle.None,BackColor=Paper,ForeColor=Navy,ScrollBars=ScrollBars.Vertical};
    readonly NumericUpDown streak=new(){Maximum=365},change=new(){Maximum=10000};
    void BuildSettings()
    {
        void Add(Control c,int x,int y,int w,int h){c.SetBounds(x,y,w,h);settings.Controls.Add(c);}
        Add(LabelFor("非项目关键词",14,true),26,20,330,37);
        Add(LabelFor("每行一个，项目名包含任一词就计 0。外派优先。",9),26,61,405,28);
        Add(words,26,105,365,182);
        Add(LabelFor("命中预览",14,true),433,20,360,37);
        Add(LabelFor("全月份    /    项目、匹配词与去重人数",9),433,61,406,28);
        Add(matches,433,105,385,182);
        Add(LabelFor("业务预警",14,true),26,310,330,38);
        Add(LabelFor("连续排班天数"),26,364,127,31);Add(streak,165,365,90,30);
        Add(LabelFor("项目日均变化幅度（%）"),296,364,202,31);Add(change,514,365,102,30);
        Add(LabelFor("设为 0 可关闭该项预警",9),643,364,177,32);
        Add(zeroAtSix,26,414,550,32);
        Add(LabelFor("保存后重算已导入的月份。仅关键词和阈值写入程序旁的 settings.json，离职选项本次有效。",9),26,459,794,34);
        Add(Btn("保存并重算",ApplySettings,135,true),26,514,135,37);
        Add(Btn("恢复默认",()=>{FillSettings(new());zeroAtSix.Checked=false;}),175,514,135,37);
        Add(Btn("导入设置",LoadSettings),324,514,135,37);Add(Btn("另存设置",SaveSettings),473,514,135,37);
        words.TextChanged+=(_,_)=>Preview();FillSettings(options);
    }
    void FillSettings(Preferences prefs){streak.Value=prefs.Streak;change.Value=prefs.Change;words.Lines=prefs.Keywords;Preview();}
    Preferences ReadSettings()=>(new Preferences{Keywords=words.Lines,Streak=(int)streak.Value,Change=(int)change.Value}).Clean();
    void Preview()
    {
        var prefs=ReadSettings();var found=new List<string>();
        foreach(var g in analysis.Parts.GroupBy(p=>p.Key))
        {
            var keys=prefs.Matches(g.Key);if(keys.Length==0)continue;
            found.Add($"  {g.Key}   ·   {string.Join("、",keys)}   ·   {g.Select(p=>p.Id).Distinct().Count()} 人"+(g.First().Line.External?"   外派留空":""));
        }
        matches.Text=found.Count==0?"  暂无匹配，导入排班后可在此检查。":string.Join("\r\n\r\n",found);
    }
    void LoadSettings()
    {
        using var dlg=new OpenFileDialog{Title="读取关键词与预警阈值",Filter="设置文件|*.json"};
        if(dlg.ShowDialog(this)!=DialogResult.OK)return;
        try{FillSettings(Preferences.Load(dlg.FileName));foot.Text="已读取设置，请核对预览后保存并重算。";}catch(Exception ex){Error(ex.Message);}
    }
    void SaveSettings()
    {
        using var dlg=new SaveFileDialog{FileName="settings.json",Filter="设置文件|*.json",OverwritePrompt=true};
        if(dlg.ShowDialog(this)!=DialogResult.OK)return;
        try{if(!dlg.FileName.EndsWith(".json",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("请选择 .json 文件。");ReadSettings().Save(dlg.FileName);foot.Text="设置已另存。";}
        catch(Exception ex){Error(ex.Message);}
    }
    bool appliedZero;
    async void ApplySettings()
    {
        var prefs=ReadSettings();bool zero=zeroAtSix.Checked;
        await Work("正在重算所有月份…",async ct=>{
            var results=await Task.Run(()=>months.Select(m=>Rules.Calculate(m.Input with{Options=prefs,ZeroAtSix=zero},ct)).ToArray(),ct);
            ct.ThrowIfCancellationRequested();
            options=prefs;appliedZero=zero;
            for(int k=0;k<results.Length;k++)months[k].Update(results[k]);
            Adopt(new Analysis(months));Preview();
            try{options.Save(Preferences.FileName);foot.Text="已保存设置并完成重算。离职选项仅本次有效。";}
            catch(Exception ex){foot.Text="本次设置已生效，写入失败。请另存设置。";Error(foot.Text+"\n"+ex.Message);}
        });
    }
}
#endif
