#if WINDOWS
using System.Diagnostics;
namespace GpOutput;
internal sealed partial class MainWindow : Form
{
    internal static readonly Color Navy=Hex("17324D"),Teal=Hex("087E74"),Paper=Hex("F2F6F9"),Night=Hex("071828");
    static FontFamily? demoFamily;
    static Font UiFont(float size,FontStyle style=FontStyle.Regular)=>demoFamily==null?new Font("Microsoft YaHei UI",size,style):new Font(demoFamily,size,style);
    static Color Hex(string s)=>ColorTranslator.FromHtml("#"+s);
    static readonly string[] Pages=["数据总览","数据导入","产出管理","项目大盘","人员分析","预警中心","数据大屏","系统设置"];
    readonly List<Period> months=[];
    Analysis analysis=new([]);
    Report? report;
    Preferences options=new();
    CancellationTokenSource? operation;
    readonly Panel bar=new(){BackColor=Navy},body=new();
    readonly FlowLayoutPanel filters=new(){WrapContents=false,AutoScroll=true},actions=new(){WrapContents=false,AutoScroll=true};
    readonly Label title=LabelFor("数据导入",16,true),info=LabelFor(""),foot=LabelFor("仅在本机处理  ·  退出后清空排班数据",9);
    readonly Button[] nav=Pages.Select((p,i)=>ActionButton($"  {i+1:00}     {p}")).ToArray();
    readonly Button add=ActionButton("导入 GP",true),save=ActionButton("导出产出表",true),html=ActionButton("导出 HTML"),excel=ActionButton("导出 Excel"),cancel=ActionButton("取消"),open=ActionButton("打开结果"),dates=ActionButton("日期区间");
    readonly CheckBox exportAll=new(){Text="全部分析",AutoSize=true,Margin=new(0,8,6,0)};
    readonly ProgressBar progress=new(){Style=ProgressBarStyle.Marquee,Visible=false};
    readonly ComboBox month=Choice(122),project=Choice(165),person=Choice(180),status=Choice(108),issueType=Choice(170),issueLevel=Choice(116);
    readonly TextBox search=new(){Width=155,PlaceholderText="姓名 / 项目 / GP 行",Margin=new(3,6,5,0)};
    readonly DashboardView charts=new();
    readonly System.Windows.Forms.Timer delay=new(){Interval=220},timer=new(){Interval=7000};
    readonly DataGridView grid=new(){VirtualMode=true,ReadOnly=true,RowHeadersVisible=false,BackgroundColor=Color.White,BorderStyle=BorderStyle.None,AllowUserToResizeRows=false,AllowUserToAddRows=false,AllowUserToDeleteRows=false,EnableHeadersVisualStyles=false,SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=false,CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal,GridColor=Hex("E5ECF1"),ColumnHeadersHeight=38,ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing};
    readonly Panel settings=new(){AutoScroll=true,BackColor=Color.White};
    readonly CheckBox zeroAtSix=new(){Text="普通项目离职截止 18:00 按 0 计（默认 1）",AutoSize=true};
    TableData current=new("",[],[]);
    int[] order=[];
    int page=1,sortCol=-1,mode;
    bool descending,binding,busy,full;
    DateTime? since,until;
    string? saved;
    FormWindowState savedState;
    Rectangle savedBounds;
    int U(int n)=>(int)Math.Round(n*DeviceDpi/96d);
    static ComboBox Choice(int width)=>new(){DropDownStyle=ComboBoxStyle.DropDownList,Width=width,Margin=new(0,6,9,0),MaxDropDownItems=18,IntegralHeight=false,DropDownHeight=340};
    sealed record Item(string Key,string Label){public override string ToString()=>Label;}
    static string Key(ComboBox box)=>(box.SelectedItem as Item)?.Key??"";
    static void Choose(ComboBox box,string key){int i=box.Items.Cast<Item>().ToList().FindIndex(x=>x.Key==key);if(box.Items.Count>0)box.SelectedIndex=Math.Max(0,i);}
    static void Bind(ComboBox box,string any,IEnumerable<Item> items,string? value=null)
    {
        var key=value??Key(box);box.BeginUpdate();box.Items.Clear();box.Items.Add(new Item("",any));box.Items.AddRange(items.Cast<object>().ToArray());Choose(box,key);box.EndUpdate();
    }
    Period? Selected=>months.FirstOrDefault(m=>m.Label==Key(month))??months.LastOrDefault();
    static Label LabelFor(string text,float size=10,bool strong=false)=>new(){Text=text,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft,ForeColor=Navy,Margin=Padding.Empty,Font=UiFont(size,strong?FontStyle.Bold:FontStyle.Regular)};
    static Button ActionButton(string text,bool main=false)=>new(){Text=text,Height=34,Width=112,Margin=new(0,1,8,1),Cursor=Cursors.Hand,FlatStyle=FlatStyle.Flat,FlatAppearance={BorderSize=main?0:1,BorderColor=Hex("CCDAE2")},BackColor=main?Teal:Color.White,ForeColor=main?Color.White:Navy,UseVisualStyleBackColor=false};
    Button Btn(string text,Action action,int width=110,bool main=false)
    {
        var b=ActionButton(text,main);b.Size=new(U(width),U(34));b.Click+=(_,_)=>action();return b;
    }
    static void Error(string text)=>MessageBox.Show(text,"GP 产出助手 · 请核对",MessageBoxButtons.OK,MessageBoxIcon.Warning);
    bool Confirm(string question)=>MessageBox.Show(this,question,"GP 产出助手",MessageBoxButtons.YesNo,MessageBoxIcon.Question)==DialogResult.Yes;
    public MainWindow(string[]? files=null,bool test=false)
    {
        SuspendLayout();Text="GP 产出助手   /   v1.1.0";Font=UiFont(9.5f);AutoScaleDimensions=new SizeF(96,96);AutoScaleMode=AutoScaleMode.Dpi;
        MinimumSize=new(1080,710);ClientSize=new(1400,850);BackColor=Paper;StartPosition=FormStartPosition.CenterScreen;AllowDrop=true;KeyPreview=true;
        var logo=LabelFor("    GP   产出助手",13,true);logo.ForeColor=Color.White;logo.SetBounds(0,18,166,48);bar.Controls.Add(logo);
        var version=LabelFor("        v1.1.0   /   离线版",8.5f);version.ForeColor=Hex("B7CEDB");version.SetBounds(0,58,166,26);bar.Controls.Add(version);
        for(int i=0;i<nav.Length;i++)
        {
            int index=i;var b=nav[i];b.FlatAppearance.BorderSize=0;b.FlatAppearance.MouseOverBackColor=Hex("26536C");b.TextAlign=ContentAlignment.MiddleLeft;b.SetBounds(10,108+54*i,146,45);b.Click+=(_,_)=>Page(index);bar.Controls.Add(b);
        }
        var local=LabelFor("    F11   全屏    Esc   退出",8.5f);local.ForeColor=Hex("B7CEDB");local.Dock=DockStyle.Bottom;local.Height=58;bar.Controls.Add(local);
        body.Controls.AddRange([title,add,save,html,excel,exportAll,filters,actions,info,charts,grid,settings]);Controls.AddRange([bar,body,foot,progress,cancel,open]);cancel.Visible=open.Visible=false;
        filters.Controls.AddRange([month,project,person,status,search,dates,Btn("清空",ResetFilters,70)]);
        Bind(status,"所有状态",new[]{"在岗","新入职","离职","外派","非项目","产假","试用期"}.Select(x=>new Item(x,x)));
        foreach(var b in new[]{month,project,person,status,issueLevel,issueType}) b.SelectedIndexChanged+=(_,_)=>{
            if(binding||busy)return;if(b==month){since=until=null;dates.Text="日期区间";}Render();
        };
        search.TextChanged+=(_,_)=>{if(binding)return;delay.Stop();delay.Start();};delay.Tick+=(_,_)=>{delay.Stop();if(!busy)Render();};
        dates.Click+=(_,_)=>RangeDialog();add.Click+=(_,_)=>Pick();save.Click+=async(_,_)=>await Export("month");html.Click+=async(_,_)=>await Export("html");excel.Click+=async(_,_)=>await Export("xlsx");
        cancel.Click+=(_,_)=>operation?.Cancel();open.Click+=(_,_)=>{try{if(saved!=null)Process.Start(new ProcessStartInfo(saved){UseShellExecute=true});}catch(Exception ex){Error(ex.Message);}};
        grid.DefaultCellStyle=new DataGridViewCellStyle{BackColor=Color.White,ForeColor=Navy,SelectionBackColor=Hex("D4F0EA"),SelectionForeColor=Navy,Padding=new Padding(6,0,4,0)};
        grid.ColumnHeadersDefaultCellStyle=new DataGridViewCellStyle{BackColor=Hex("DDEAF1"),ForeColor=Navy,SelectionBackColor=Hex("DDEAF1"),Padding=new Padding(5,0,2,0),Font=UiFont(9,FontStyle.Bold)};
        grid.AlternatingRowsDefaultCellStyle.BackColor=Hex("F8FBFD");grid.RowTemplate.Height=33;
        grid.CellValueNeeded+=(_,e)=>{if(e.RowIndex>=0&&e.RowIndex<order.Length&&e.ColumnIndex>=0&&e.ColumnIndex<current.Titles.Length)e.Value=current.Rows[order[e.RowIndex]][e.ColumnIndex];};
        grid.CellFormatting+=StyleCell;grid.CellDoubleClick+=(_,e)=>{if(e.RowIndex>=0)Drill(order[e.RowIndex]);};grid.ColumnHeaderMouseClick+=(_,e)=>SortColumn(e.ColumnIndex);
        charts.Navigate=Navigate;charts.Import=Pick;timer.Tick+=(_,_)=>{charts.Slide++;charts.Invalidate();};
        DragEnter+=(_,e)=>{if(!busy&&e.Data?.GetDataPresent(DataFormats.FileDrop)==true)e.Effect=DragDropEffects.Copy;};DragDrop+=async(_,e)=>{if(!busy&&e.Data?.GetData(DataFormats.FileDrop) is string[] paths)await Import(paths);};
        KeyDown+=(_,e)=>{if(busy)return;if(e.KeyCode==Keys.F11){ScreenMode(!full);e.Handled=true;}else if(e.KeyCode==Keys.Escape&&full)ScreenMode(false);else if(e.Control&&e.KeyCode==Keys.O)Pick();else if(e.Control&&e.KeyCode==Keys.F)search.Focus();};
        FormClosing+=(_,e)=>{if(busy){operation?.Cancel();e.Cancel=true;}};FormClosed+=(_,_)=>{timer.Dispose();delay.Dispose();};
        if(!test)try{options=Preferences.Load(Preferences.FileName);}catch(Exception){foot.Text="设置无法读取，已恢复默认。请核对系统设置。";}
        BuildSettings();RefreshChoices();Page(1);ResumeLayout();SizeChanged+=(_,_)=>Arrange();Shown+=async(_,_)=>{Arrange();if(files?.Length>0)await Import(files);};
    }
    void Arrange()
    {
        int pad=U(18),left=full?0:U(166),h=ClientSize.Height;bar.Visible=!full;bar.SetBounds(0,0,left,h);
        body.SetBounds(left+pad,U(12),ClientSize.Width-left-2*pad,h-U(full?24:62));int w=body.Width;
        foot.SetBounds(left+pad,h-U(49),w-U(305),U(46));foot.Visible=!full;open.SetBounds(ClientSize.Width-U(132),h-U(42),U(115),U(32));open.Visible=!full&&!busy&&saved!=null;
        progress.SetBounds(ClientSize.Width-U(317),h-U(35),U(190),U(16));cancel.SetBounds(ClientSize.Width-U(115),h-U(42),U(98),U(32));
        int right=w;
        foreach(var b in new Control[]{excel,html,exportAll,save,add})
        {
            int wide=U(b==exportAll?100:110);right-=wide;b.Visible=!full;b.SetBounds(right,U(b==exportAll?13:5),wide,U(34));right-=U(9);
        }
        title.SetBounds(0,0,Math.Max(0,right),U(45));title.Visible=!full;
        bool has=months.Count>0,showFilters=!full&&page is not (1 or 7)&&has;filters.Visible=showFilters;
        filters.SuspendLayout();
        bool compact=w<U(990);
        month.Width=U(compact?98:122);project.Width=U(compact?128:165);person.Width=U(compact?142:180);
        status.Width=U(compact?93:108);search.Width=U(compact?131:155);dates.Width=U(compact?92:112);
        filters.SetBounds(0,U(52),w,U(51));filters.ResumeLayout();
        int y=full?0:showFilters?U(103):U(55);
        actions.Visible=page!=0&&page!=7&&(has||page==1);if(full)actions.Visible=false;
        actions.SetBounds(0,y,w,U(46));if(actions.Visible)y+=U(46);
        info.SetBounds(0,y,w,U(32));info.Visible=!full&&page!=7;if(info.Visible)y+=U(39);
        int available=body.Height-y;bool table=has&&page is >=1 and <=5;
        int height=!has||page is 0 or 6?available:page is 1 or 2?0:Math.Min(U(365),Math.Max(U(92),available-U(182)));
        charts.Visible=page!=7&&height>0;charts.SetBounds(0,y,w,Math.Max(0,height));
        if(height>0)y+=height+U(10);grid.Visible=table;grid.SetBounds(0,y,w,Math.Max(0,body.Height-y));
        settings.Visible=page==7;settings.SetBounds(0,U(60),w,Math.Max(0,body.Height-U(60)));
    }
    void RefreshChoices(string? label=null)
    {
        binding=true;
        Bind(month,"全部月份",months.Select(m=>new Item(m.Label,m.Label)),label);
        Bind(project,"全部项目",analysis.Parts.Select(p=>p.Key).Distinct().Order().Select(s=>new Item(s,s)));
        Bind(person,"全部人员",analysis.Parts.DistinctBy(p=>p.Id).OrderBy(p=>p.Person.Name).Select(p=>new Item(p.Id,p.Person.Name+"  ·  "+p.Link)));
        Bind(issueLevel,"全部级别",new[]{"警告","业务预警","提示"}.Select(x=>new Item(x,x)));
        Bind(issueType,"全部类型",analysis.Issues.GroupBy(i=>i.Code).OrderByDescending(g=>g.Count()).Select(g=>new Item(g.Key,$"{Report.IssueTitle(g.Key)}  ({g.Count()})")));
        binding=false;
    }
    void ResetFilters()
    {
        binding=true;foreach(var box in new[]{month,person,project,status,issueLevel,issueType})box.SelectedIndex=0;
        search.Clear();since=until=null;dates.Text="日期区间";binding=false;Render();
    }
    Query Criteria()
    {
        Period? selected=Key(month)==""?null:Selected;
        return new(since??selected?.Month,until??selected?.Date(selected.Input.Length),Key(project),Key(person),Key(status),search.Text.Trim(),page==2);
    }
    void Page(int index)
    {
        if(busy)return;if(index!=6)timer.Stop();mode=0;page=index;title.Text=Pages[index];charts.Page=page;charts.Slide=0;
        BackColor=body.BackColor=page==6?Night:Paper;title.ForeColor=info.ForeColor=foot.ForeColor=exportAll.ForeColor=page==6?Color.White:Navy;
        for(int i=0;i<nav.Length;i++){nav[i].BackColor=i==page?Teal:Navy;nav[i].ForeColor=i==page?Color.White:Hex("D6E5F2");}
        foreach(Control old in actions.Controls.Cast<Control>().ToArray()){actions.Controls.Remove(old);if(old!=issueLevel&&old!=issueType)old.Dispose();}
        void ActionBar(params Control[] items)=>actions.Controls.AddRange(items);
        switch(index)
        {
            case 1:ActionBar(Btn("选择参考样表",()=>Sample(false),130),Btn("移除样表",()=>Sample(true)),Btn("调整工作日",Calendar),Btn("分析截止日",ThroughDialog),Btn("移除月份",Remove),Btn("查看产出",()=>{if(ActiveMonth is Period m){ResetFilters();Choose(month,m.Label);Page(2);}},110,true));break;
            case 2:ActionBar(Btn("人员校对",EditSelected,110,true),Btn("调整工作日",Calendar),Btn("逐日产出",()=>Mode(0)),Btn("项目时间线",()=>Mode(1)),Btn("查看预警",()=>Page(5)));break;
            case 3:ActionBar(Btn("项目汇总",()=>Mode(0)),Btn("月度投入",()=>Mode(1)),Btn("项目流动",()=>Mode(2)),Btn("项目时间线",()=>Mode(3)),Btn("日 / 月趋势",NextChart));break;
            case 4:ActionBar(Btn("人员战斗力",()=>Mode(0)),Btn("个人月度",()=>Mode(1)),Btn("项目时间线",()=>Mode(2)),Btn("日 / 月趋势",NextChart),Btn("人员校对",EditSelected));break;
            case 5:ActionBar(issueLevel,issueType,Btn("查看详情",DetailDialog),Btn("定位与校对",EditSelected,125,true));break;
            case 6:var play=Btn(timer.Enabled?"暂停轮播":"开始轮播",()=>{});play.Click+=(_,_)=>{timer.Enabled=!timer.Enabled;play.Text=timer.Enabled?"暂停轮播":"开始轮播";};ActionBar(Btn("全屏   F11",()=>ScreenMode(true),120,true),play,Btn("下一屏",NextChart));break;
            case 7:Preview();break;
        }
        Render();Arrange();
    }
    void NextChart(){charts.Slide++;charts.Invalidate();}
    void Mode(int value){mode=value;Render();}
    void ScreenMode(bool on)
    {
        if(on==full)return;
        if(on){if(months.Count==0)return;Page(6);savedState=WindowState;savedBounds=Bounds;full=true;WindowState=FormWindowState.Normal;FormBorderStyle=FormBorderStyle.None;Bounds=Screen.FromControl(this).Bounds;}
        else {full=false;FormBorderStyle=FormBorderStyle.Sizable;Bounds=savedBounds;WindowState=savedState;}
        Arrange();
    }
    void Navigate(int target,string key)
    {
        if(busy)return;if(full)ScreenMode(false);binding=true;
        if(target==-1){Choose(month,"");since=DateTime.ParseExact(key.Length==7?key+"-01":key,"yyyy-MM-dd",null);until=key.Length==7?since.Value.AddMonths(1).AddDays(-1):since;dates.Text=key;target=2;}
        else if(key!="")Choose(target==3?project:target==4?person:issueLevel,key);
        binding=false;Page(target);if(target==3&&key!="")Mode(3);if(target==4&&key!="")Mode(1);
    }
    void Render()
    {
        bool has=months.Count>0;save.Enabled=excel.Enabled=html.Enabled=exportAll.Enabled=has;
        var r=report=has?analysis.View(page is 1 or 7?new():Criteria()):null;
        charts.Data=r;charts.Invalidate();
        if(r==null){info.Text="按月份自动识别，支持多选或拖放。";grid.RowCount=0;return;}
        if(page==7)return;
        if(page==5 && (Key(issueLevel)!=""||Key(issueType)!=""))r.RestrictIssues(Key(issueLevel),Key(issueType));
        info.Text=page switch {
            0=>r.Scope+"     ·     点击图表查看明细，清空可返回全部数据",
            1=>"选择下方月份匹配样表或调整日历。重复月份会先询问再替换。",
            2=>r.Caption+"    ·    双击校对，导出产出表始终为所选月全员",
            3=>"双击项目查看人员时间线。日均投入按工作日计算，环比取上月相同数量的工作日。",
            4=>"战斗力仅反映排班贡献与工作负荷，不代表绩效。双击人员查看项目时间线。",
            5=>$"当前显示 {r.Issues.Length} 条，包含月末空白检查。双击查看原始内容和处理建议。",
            _=>"按 F11 全屏，Esc 返回。轮播每 7 秒切换一次。"};
        if(page is 0 or 6)return;
        TableData table=page switch {
            1=>new("数据导入",["月份","GP 文件","同月参考样表","人数","工作日","分析截止日","全月产出","应出勤","待定人数","已校对"],months.Select(m=>new object?[]{m.Label,Path.GetFileName(m.Path),Path.GetFileName(m.Sample)??"未添加",m.Input.People.Count,m.Input.Workdays,m.Date(m.Through).ToString("yyyy-MM-dd"),m.Result.Total,m.Result.Attendance,m.Result.Pending,m.Edited.Count}).ToArray()),
            2=>mode==0?r.Matrix():r.Timeline(),
            3 when mode==1=>new("项目月度",["月份","项目","内部产出","人数","排班行天","加班行天","工作日产出","环比"],r.ProjectMonths.ToArray()),
            3 when mode==2=>new("项目流动",["日期","姓名","转出项目","转入项目","GP 行"],r.Transfers.ToArray()),
            3=>mode==0?r.ProjectTable():r.Timeline(),
            4 when mode==1=>new("人员月度",["月份","姓名","跨月关联","内部产出","应出勤","排班","加班","请假","非项目","外派","GP 行"],r.PersonMonths.ToArray()),
            4=>mode==0?r.MemberTable():r.Timeline(),
            _=>r.IssueTable()};
        bool same=table.Name==current.Name;grid.SuspendLayout();grid.RowCount=0;current=table;order=Enumerable.Range(0,table.Rows.Length).ToArray();
        if(!same)
        {
            grid.Columns.Clear();sortCol=-1;
            for(int i=0;i<table.Titles.Length;i++)
            {
                string name=table.Titles[i];int width=name switch {"影响" or "建议"=>310,"原始内容" or "GP 文件" or "同月参考样表" or "涉及项目"=>210,"跨月关联" or "项目" or "GP 位置" or "末月环比" or "环比"=>164,"姓名" or "日期" or "分析截止日"=>125,_=>i>4&&table.Name=="逐日产出"?61:100};
                grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText=name,Width=U(width),Frozen=i==0||table.Name=="逐日产出"&&i==1,SortMode=DataGridViewColumnSortMode.Programmatic});
            }
        }
        if(sortCol>=0)ApplySort();grid.RowCount=order.Length;
        if(page==1&&order.Length>0){int row=Array.IndexOf(order,months.IndexOf(Selected!));if(row>=0)grid.CurrentCell=grid[0,row];}
        grid.ResumeLayout();grid.Invalidate();
        if(table.Rows.Length==0)info.Text="当前条件下没有记录。可清空筛选，或切换其他明细。";
    }
    void StyleCell(object? sender,DataGridViewCellFormattingEventArgs e)
    {
        if(e.RowIndex<0||e.RowIndex>=order.Length||e.ColumnIndex<0||report==null||e.CellStyle==null)return;
        int idx=order[e.RowIndex],col=e.ColumnIndex;var style=e.CellStyle;
        if(current.Name=="逐日产出"||current.Name=="项目时间线")
        {
            if(idx>=report.Parts.Count)return;
            var p=report.Parts[idx];
            if(col==0)style.BackColor=Hex(p.Line.NameFill);
            if(col==1){style.BackColor=Hex(p.Line.Project.Fill);style.ForeColor=Hex(p.Line.Project.Ink);}
            if(current.Name=="逐日产出"&&col>=5)style.BackColor=col-4<=p.Period.Input.Length?Hex(p.Line.Days[col-4].Fill):Hex("F3F6F9");
        }
        if(current.Name=="预警中心"&&col==0)style.BackColor=(e.Value as string) switch {"警告"=>Hex("FFE1DE"),"业务预警"=>Hex("FFF1D7"),_=>Hex("E0F3EF")};
    }
    void SortColumn(int index){if(index<0)return;descending=sortCol==index&&!descending;sortCol=index;ApplySort();grid.Invalidate();}
    void ApplySort()
    {
        var sorted=order.OrderBy(i=>current.Rows[i][sortCol]);order=(descending?sorted.Reverse():sorted).ToArray();
        foreach(DataGridViewColumn c in grid.Columns)c.HeaderCell.SortGlyphDirection=c.Index!=sortCol?SortOrder.None:descending?SortOrder.Descending:SortOrder.Ascending;
    }
    int CurrentRow=>grid.CurrentCell!=null&&grid.CurrentCell.RowIndex<order.Length?order[grid.CurrentCell.RowIndex]:-1;
    Period? ActiveMonth=>page==1&&CurrentRow>=0?months[CurrentRow]:Selected;
    void Drill(int i)
    {
        if(report==null)return;
        switch(current.Name)
        {
            case "数据导入":ResetFilters();Choose(month,months[i].Label);Page(2);break;
            case "项目大盘":Navigate(3,report.Projects[i].Project);break;
            case "人员战斗力":Navigate(4,report.People[i].Id);Mode(2);break;
            case "项目月度":var entry=current.Rows[i];Choose(month,(string)entry[0]!);Navigate(3,(string)entry[1]!);break;
            case "预警中心":DetailDialog();break;
            case "项目流动":Navigate(-1,(string)current.Rows[i][0]!);break;
            default:EditSelected();break;
        }
    }
    async Task Work(string text,Func<CancellationToken,Task> action)
    {
        if(busy)return;busy=true;bool playing=timer.Enabled;delay.Stop();timer.Stop();body.Enabled=bar.Enabled=false;cancel.Visible=progress.Visible=true;open.Visible=false;foot.Text=text;
        using var source=new CancellationTokenSource();operation=source;
        try{await action(source.Token);if(foot.Text==text)foot.Text="操作完成";}
        catch(OperationCanceledException){foot.Text="已取消，原文件保持不变。";}
        catch(Exception ex){foot.Text="操作失败，请核对文件格式、日期或写入权限。";Error(ex.Message);}
        finally{if(playing&&page==6)timer.Start();busy=false;operation=null;body.Enabled=bar.Enabled=true;cancel.Visible=progress.Visible=false;Arrange();}
    }
    void Pick()
    {
        using var dialog=new OpenFileDialog{Title="按月选择 GP 排班表",Filter="Excel 工作簿|*.xlsx",Multiselect=true};
        if(dialog.ShowDialog(this)==DialogResult.OK)_=Import(dialog.FileNames);
    }
    async Task Import(string[] paths)
    {
        if(busy||paths.Length==0)return;bool loaded=false;var accepted=new List<Period>();var failures=new List<string>();
        await Work("正在导入…",async ct=>{
            foreach(string path in paths)
            {
                ct.ThrowIfCancellationRequested();foot.Text=$"正在分析 {accepted.Count+failures.Count+1} / {paths.Length}    {Path.GetFileName(path)}";
                try
                {
                    if(!path.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase))throw new InvalidDataException("请选择 .xlsx 排班表。");
                    bool zero=appliedZero;
                    var item=await Task.Run(()=>{var s=ExcelInput.Read(path,null,ct);s.Options=options;s.ZeroAtSix=zero;return new Period(Rules.Calculate(s,ct),path);},ct);
                    if(months.Concat(accepted).Any(m=>m.Month==item.Month)&&!Confirm($"{item.Label} 已存在。用 {Path.GetFileName(path)} 替换该月及其手工校对？"))continue;
                    accepted.RemoveAll(m=>m.Month==item.Month);accepted.Add(item);
                }
                catch(Exception ex) when(ex is not OperationCanceledException){failures.Add(Path.GetFileName(path)+"   "+ex.Message);}
            }
            if(accepted.Count>0)
            {
                var next=months.Where(m=>accepted.All(n=>n.Month!=m.Month)).Concat(accepted).ToArray();
                var model=await Task.Run(()=>new Analysis(next),ct);ct.ThrowIfCancellationRequested();
                Adopt(model,next.Length==1?next[0].Label:"");loaded=true;
            }
            foot.Text=$"已导入 {accepted.Count} 个月    {failures.Count} 个文件出错";
        });
        if(failures.Count>0)Error("以下文件未导入，其他月份可以继续使用。\n"+string.Join("\n",failures));
        if(loaded){ResetFilters();if(months.Count==1)Choose(month,months[0].Label);Page(0);}
    }
    void Adopt(Analysis model,string? label=null)
    {
        analysis=model;months.Clear();months.AddRange(model.Months);RefreshChoices(label);saved=null;Render();Arrange();
    }
    void Remove()
    {
        if(ActiveMonth is not Period m||!Confirm($"移除 {m.Label} 的内存数据与校对？原文件会保留。"))return;
        Adopt(new Analysis(months.Where(x=>x!=m)),"");ResetFilters();
    }
    async void Sample(bool remove)
    {
        if(ActiveMonth is not Period m){Error("请先导入 GP。");return;}
        string? sample=null;
        if(!remove){using var dialog=new OpenFileDialog{Title=$"选择 {m.Label} 参考样表",Filter="Excel 工作簿|*.xlsx"};if(dialog.ShowDialog(this)!=DialogResult.OK)return;sample=dialog.FileName;}
        await Work("正在匹配同月样表…",async ct=>{
            var result=await Task.Run(()=>{
                var input=ExcelInput.Read(m.Path,sample,ct);
                if(input.Month!=m.Month||!input.People.Select(p=>(p.Row,p.Name)).SequenceEqual(m.Input.People.Select(p=>(p.Row,p.Name))))throw new InvalidDataException("GP 人员或月份已改变，请重新导入。");
                input.Rest.AsSpan().Clear();m.Input.Rest.CopyTo(input.Rest,0);input.Options=options;input.ZeroAtSix=m.Input.ZeroAtSix;
                for(int i=0;i<input.People.Count;i++)if(m.Edited.Contains(input.People[i].Row))input.People[i]=m.Input.People[i];
                return Rules.Calculate(input,ct);
            },ct);
            ct.ThrowIfCancellationRequested();m.Sample=sample;m.Update(result);Adopt(new Analysis(months),m.Label);
        });
    }
    bool ExportPrompt(string scope,int alerts,string kind)
    {
        using var dlg=Dialog("导出确认",294);
        var header=LabelFor($"导出 {kind}",14,true);header.SetBounds(22,15,496,40);
        var text=LabelFor(scope.Replace("\n","\r\n"));text.SetBounds(22,67,496,85);
        var note=LabelFor($"{alerts} 项需核对。文件含实名数据，请妥善保管。",10,true);note.ForeColor=Hex("9E5020");note.SetBounds(22,161,496,36);
        dlg.Controls.AddRange([header,text,note]);var ok=Confirm(dlg,232);ok.Text="选择保存位置";ok.DialogResult=DialogResult.OK;
        return Present(dlg,"export");
    }
    async Task Export(string type)
    {
        if(busy||report==null)return;bool monthly=type=="month";var target=ActiveMonth;if(target==null)return;
        if(monthly&&months.Count>1&&Key(month)==""&&page!=1)
        {
            using var choose=Dialog("选择要导出的月份",150);var combo=Choice(470);combo.SetBounds(25,24,470,35);Bind(combo,"请选月份",months.Select(m=>new Item(m.Label,m.Label)),target.Label);choose.Controls.Add(combo);
            var done=Confirm(choose,85);done.Text="导出本月";done.DialogResult=DialogResult.OK;
            if(choose.ShowDialog(this)!=DialogResult.OK||Key(combo)=="")return;target=months.Single(m=>m.Label==Key(combo));
        }
        var snapshot=exportAll.Checked?analysis.View(new()):report;
        int alerts=monthly?analysis.Issues.Count(i=>i.Month==target.Month&&i.Level!="提示"):snapshot.Alerts;
        string scope=monthly?$"{target.Label} 全月全员产出":snapshot.Scope+"\n"+snapshot.Caption;
        if(!ExportPrompt(scope,alerts,monthly?"产出表":type.ToUpperInvariant()))return;
        bool pageHtml=type=="html";
        using var dlg=new SaveFileDialog{Title=monthly?"导出产出表":"导出分析报告",Filter=pageHtml?"离线网页|*.html":"Excel 工作簿|*.xlsx",OverwritePrompt=true,FileName=monthly?$"产出_{target.Label}.xlsx":$"产出分析_{DateTime.Now:yyyyMMdd_HHmm}.{type}"};
        if(dlg.ShowDialog(this)!=DialogResult.OK)return;
        string dest=dlg.FileName;
        if(months.SelectMany(m=>new[]{m.Path,m.Sample}).Any(p=>p!=null&&Path.GetFullPath(p).Equals(Path.GetFullPath(dest),StringComparison.OrdinalIgnoreCase))){Error("不能覆盖 GP 或样表。");return;}
        await Work("正在生成并校验文件…",async ct=>{await Task.Run(()=>{if(monthly)ExcelOutput.Save(target.Result,dest,true,ct);else Reports.Save(snapshot,dest,true,ct);},ct);saved=dest;foot.Text="已保存   "+dest;});
    }
}
#endif
