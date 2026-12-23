namespace GpOutput;

// A report is a snapshot of a query. The UI, XLSX and HTML share these aggregates.
internal sealed class Report
{
    public readonly Period[] Months;
    public readonly List<Part> Parts;
    public Issue[] Issues {get;private set;}
    public void RestrictIssues(string level,string code)=>Issues=Issues.Where(i=>(level==""||i.Level==level)&&(code==""||i.Code==code)).ToArray();
    public readonly Member[] People;
    public readonly ProjectStat[] Projects;
    public readonly Trend[] Daily, Monthly;
    public readonly string Scope, Method;
    public string Caption=>$"{People.Length} 人    {Projects.Length} 个项目    内部产出 {Total:0.#}    应出勤 {Attendance}    待定 {Pending} 人月    需核对 {Alerts} 项";
    public readonly decimal Total, Leave;
    public readonly int Attendance, Pending, Extra, Working;
    public readonly Query Filter;
    public readonly List<object?[]> Transfers = [];
    public readonly List<object?[]> PersonMonths = [];
    public readonly List<object?[]> ProjectMonths = [];
    public readonly DateTime Generated = DateTime.Now;
    public int Alerts => Issues.Count(i=>i.Level!="提示");
    internal sealed class Bucket
    {
        public decimal Output, Leave;
        public int Assigned, Extra, Training, External;
        public Trend Finish(string key) => new(key,Output,Assigned,Extra,Training,External,Leave);
    }
    // Masks are per person and month, so overlapping project rows count once per day.
    private sealed class Load
    {
        public uint Active, Assigned, Training, External, Full, Half;
        public decimal Total;
        public int MaxExtra;
        public Dictionary<int,int>? Lanes;
    }
    private static int Count(uint mask)=>System.Numerics.BitOperations.PopCount(mask);
    public Report(Analysis analysis, Period[] months, List<Part> parts, Issue[] issues, Query query, CancellationToken ct)
    {
        Months=months; Parts=parts; Issues=issues.OrderBy(i=>i.Level switch {"警告"=>0,"业务预警"=>1,_=>2}).ThenBy(i=>i.Month).ThenBy(i=>i.Row).ToArray();Filter=query;
        var calendar=new Dictionary<DateTime,Bucket>();var masks=new Dictionary<DateTime,uint>();
        foreach(var m in months)
        {
            uint rest=0;
            foreach(int d in m.Input.Dates)
            {
                var date=m.Date(d);
                if(date<query.From||date>query.To||(!query.Full&&d>m.Through))continue;
                calendar[date]=new();
                if(m.Input.Rest[d])rest|=1u<<d;else Working++;
            }
            masks[m.Month]=rest;
        }
        var people=new List<Member>();var switches=new Dictionary<string,(int In,int Out)>();
        foreach(var member in parts.GroupBy(p=>p.Id))
        {
            ct.ThrowIfCancellationRequested();
            var first=member.First();int attendance=0,pending=0,assigned=0,extra=0,training=0,external=0,run=0,longest=0,hires=0,exits=0;
            DateTime last=default;decimal leave=0,output=0;
            foreach(var group in member.GroupBy(l=>l.Period))
            {
                var m=group.Key;var person=group.First().Person;var load=new Load();
                foreach(var p in group)
                {
                    load.Total+=p.Sum;
                    int overtime=0;
                    for(int d=p.A;d<=p.B;d++)
                    {
                        uint bit=1u<<d;load.Active|=bit;
                        calendar[m.Date(d)].Output+=p.Amount(d);
                        switch(p.KindAt(d))
                        {
                            case Kind.FullLeave:load.Full|=bit;break;
                            case Kind.HalfLeave:load.Half|=bit;break;
                        }
                        if(!p.Assigned(d)) continue;
                        load.Assigned|=bit;
                        if(p.Line.External)load.External|=bit;
                        if(p.Line.NonProject)load.Training|=bit;
                        if(p.Off(d)) overtime++;
                    }
                    load.Lanes??=[];
                    load.Lanes[p.Line.Row]=load.Lanes.GetValueOrDefault(p.Line.Row)+overtime;
                    load.MaxExtra=Math.Max(load.MaxExtra,load.Lanes[p.Line.Row]);
                }
                int due=Count(load.Active & ~masks[m.Month])+load.MaxExtra;
                if(person.Start==null) pending++;else attendance+=due;
                if(person.Start is >0 && (load.Active & (1u<<person.Start.Value))!=0)hires++;
                if(person.End is int end && (load.Active & (1u<<end))!=0)exits++;
                var overtimeDays=Count(load.Assigned & masks[m.Month]);
                var timeOff=Count(load.Full)+Count(load.Half & ~load.Full)*0.5m;
                int worked=Count(load.Assigned);
                extra+=overtimeDays;assigned+=worked;training+=Count(load.Training);external+=Count(load.External);leave+=timeOff;output+=load.Total;
                PersonMonths.Add([m.Label,person.Name,first.Link,load.Total,person.Start==null?null:due,worked,overtimeDays,timeOff,Count(load.Training),Count(load.External),person.Row]);
                for(int d=1;d<=m.Input.Length;d++)
                {
                    uint bit=1u<<d;if((load.Active&bit)==0)continue;
                    DateTime date=m.Date(d);var day=calendar[date];
                    if((load.Assigned&bit)!=0)
                    {
                        day.Assigned++;if(m.Input.Rest[d])day.Extra++;
                        run=(date-last).Days==1?run+1:1;last=date;longest=Math.Max(longest,run);
                    }
                    if((load.Training&bit)!=0)day.Training++;
                    if((load.External&bit)!=0)day.External++;
                    day.Leave+=(load.Full&bit)!=0?1:(load.Half&bit)!=0?0.5m:0;
                }
            }
            people.Add(new(member.Key,first.Person.Name,first.Link,output,attendance,pending,assigned,extra,leave,training,external,longest,string.Join("、",member.Select(p=>p.Key).Distinct()),hires,exits));
        }
        // Only adjacent changes on one lane are transfers. Parallel lanes are not transfers.
        var visibleIds=people.Select(p=>p.Id).ToHashSet();
        foreach(var flow in analysis.Transfers)
        {
            if(!calendar.ContainsKey(flow.Date) || query.Project!="" && flow.From!=query.Project && flow.To!=query.Project)continue;
            if(!visibleIds.Contains(flow.Id))continue;
            var before=switches.GetValueOrDefault(flow.From);var after=switches.GetValueOrDefault(flow.To);
            switches[flow.From]=(before.In,before.Out+1);switches[flow.To]=(after.In+1,after.Out);
            Transfers.Add([flow.Date.ToString("yyyy-MM-dd"),flow.Name,flow.From,flow.To,flow.Row]);
        }
        People=people.OrderByDescending(p=>p.Total).ToArray();
        Total=People.Sum(p=>p.Total);Attendance=People.Sum(p=>p.Attendance);Pending=People.Sum(p=>p.Pending);Extra=People.Sum(p=>p.Extra);Leave=People.Sum(p=>p.Leave);
        var projects=new List<ProjectStat>();
        bool comparable=query.Id==""&&query.Status==""&&query.Search=="";
        foreach(var g in parts.GroupBy(p=>p.Key))
        {
            ct.ThrowIfCancellationRequested();decimal total=0,regular=0;int days=0,extra=0;
            foreach(var month in g.GroupBy(p=>p.Period))
            {
                decimal amount=0,basic=0;int assigned=0,over=0;
                foreach(var l in month)
                {
                    amount+=l.Sum;
                    for(int d=l.A;d<=l.B;d++)
                    {
                        if(!l.Off(d))basic+=l.Amount(d);
                        if(!l.Assigned(d))continue;
                        assigned++;if(l.Off(d))over++;
                    }
                }
                total+=amount;regular+=basic;days+=assigned;extra+=over;
                ProjectMonths.Add([month.Key.Label,g.Key,amount,month.Select(l=>l.Id).Distinct().Count(),assigned,over,basic,Comparison(month.Key).Label]);
            }
            ChangeInfo Comparison(Period month)=>!comparable||query.From>month.Month||query.To<month.Date(month.Through)?new(null,"仅完整项目可比"):
                analysis.Changes.GetValueOrDefault((month.Month,g.Key),new ChangeInfo(null,"无可比上月"));
            var delta=Comparison(months[^1]);var change=switches.GetValueOrDefault(g.Key);
            projects.Add(new(g.Key,g.First().Type,total,g.Select(p=>p.Id).Distinct().Count(),days,extra,regular,Working,delta.Delta,delta.Label,change.In,change.Out));
        }
        Projects=projects.OrderByDescending(p=>p.Total).ToArray();
        Daily=calendar.Select(kv=>kv.Value.Finish(kv.Key.ToString("yyyy-MM-dd"))).ToArray();
        Monthly=Daily.GroupBy(t=>t.Date[..7]).Select(g=>new Trend(g.Key,g.Sum(t=>t.Total),g.Sum(t=>t.Assigned),g.Sum(t=>t.Extra),g.Sum(t=>t.Training),g.Sum(t=>t.External),g.Sum(t=>t.Leave))).ToArray();
        string range=Daily.Length==0?"无有效日期":$"{Daily[0].Date} 至 {Daily[^1].Date}";
        Scope=string.Join("  ·  ",new[]{range,query.Project,query.Id!=""?People.FirstOrDefault()?.Name??"指定人员":"",query.Status,query.Search,query.Full?"整月口径":"按各月截止日"}.Where(x=>x!=""));
        Method="单位为人天。应出勤按在职工作日加各并行行最大加班天数，待定人月未计入。排班与加班按人日去重，内部产出按项目行累加。人员贡献仅反映排班，不能衡量绩效。预警包含所选月份的数据完整性检查。";
    }
    public TableData ProjectTable()=>new("项目大盘",["项目","类型","内部产出","人数","产出占比","日均投入","加班行天","转入","转出","末月环比","排班行天"],Projects.Select(p=>new object?[]{p.Project,p.Type,p.Total,p.Count,Total==0?"—":$"{p.Total/Total:0.0%}",Working==0?null:decimal.Round(p.Regular/Working,2),p.Extra,p.In,p.Out,p.Comparison,p.Days}).ToArray());
    public TableData MemberTable()=>new("人员战斗力",["姓名","跨月关联","内部产出","应出勤","待定人月","排班天数","加班","请假","非项目","外派","最长连排","涉及项目","入职","离职"],People.Select(p=>new object?[]{p.Name,p.Link,p.Total,p.Pending>0&&p.Attendance==0?null:p.Attendance,p.Pending,p.Assigned,p.Extra,p.Leave,p.Training,p.External,p.Longest,p.Projects,p.Hires,p.Exits}).ToArray());
    public TableData IssueTable()=>new("预警中心",["级别","月份","姓名","GP 位置","项目","影响","建议","原始内容","类别"],Issues.Select(i=>new object?[]{i.Level,i.Month.ToString("yyyy-MM"),i.Name,i.Cell,i.Project,i.Text,i.Advice,i.Raw,IssueTitle(i.Code)}).ToArray());
    public static string IssueTitle(string code)=>code switch{"gap"=>"缺排班","empty"=>"空白工作日","zero"=>"非项目归零","zeroExit"=>"非项目离职","collision"=>"外派优先","maybe"=>"疑似非项目","note"=>"备注","calendar"=>"日历","noName"=>"缺姓名","noProject"=>"缺项目","start"=>"待补入职日","sample"=>"样表辅助","cutoff"=>"缺截止时间","outside"=>"任职外记录","namesake"=>"重名","color"=>"底色差异","multipleExit"=>"多个离职日","change"=>"投入变化","run"=>"连续排班","link"=>"关联冲突",_=>code};
    public TableData Timeline()=>new("项目时间线",["姓名","项目","月份","起始日","结束日","内部产出","加班","类型","状态","GP 行","跨月关联"],Parts.Select(p=>new object?[]{p.Person.Name,p.Key,p.Period.Label,p.A,p.B,p.Sum,p.Overtime,p.Type,p.Status,p.Line.Row,p.Link}).ToArray());
    public TableData Matrix()=>new("逐日产出",["姓名","项目","月份","GP 行","内部产出",..Enumerable.Range(1,31).Select(d=>d.ToString()+"日")],Parts.Select(p=>{
        object?[] row=new object?[36];row[0]=p.Person.Name;row[1]=p.Key;row[2]=p.Period.Label;row[3]=p.Line.Row;row[4]=p.Sum;
        for(int d=p.A;d<=p.B;d++)row[d+4]=p.Line.Days[d].Amount;return row;
    }).ToArray());
    public static TableData Trends(string title,Trend[] items)=>new(title,["日期","内部产出","排班人天","加班","非项目","外派","请假"],items.Select(d=>new object?[]{d.Date,d.Total,d.Assigned,d.Extra,d.Training,d.External,d.Leave}).ToArray());
    public TableData[] Tables()=>[ProjectTable(),MemberTable(),Trends("每日趋势",Daily),Trends("逐月趋势",Monthly),IssueTable(),Timeline(),
        new("人员月度",["月份","姓名","跨月关联","内部产出","应出勤","排班","加班","请假","非项目","外派","GP 行"],PersonMonths.ToArray()),
        new("项目月度",["月份","项目","内部产出","人数","排班行天","加班行天","工作日产出","环比"],ProjectMonths.ToArray()),
        new("项目流动",["日期","姓名","转出项目","转入项目","GP 行"],Transfers.ToArray()),Matrix(),
        new("统计口径",["月份","分析截止日","工作日总数","18点离职","非项目关键词","连排阈值","变化阈值%"],Months.Select(m=>new object?[]{m.Label,Filter.Full?m.Input.Length:m.Through,m.Input.Workdays,m.Input.ZeroAtSix?0:1,string.Join("、",m.Input.Options.Keywords),m.Input.Options.Streak,m.Input.Options.Change}).ToArray())];
}
