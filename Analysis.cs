namespace GpOutput;

// All mutable data belongs to a session. Rebuild affected months after a correction.
internal sealed class Period(Result result, string path, string? sample=null)
{
    public Result Result = result;
    public Schedule Input => Result.Input;
    public DateTime Month => Input.Month;
    public string Label => Month.ToString("yyyy-MM");
    public string Path => path;
    public string? Sample {get;set;} = sample;
    public int Through = LastProject(result);
    public bool ManualDate {get;set;}
    public readonly Dictionary<int,string> Links = new();
    public readonly HashSet<int> Edited = new();
    public static int LastProject(Result r) => r.Lines.Select(l=>Enumerable.Range(l.First,l.Last-l.First+1).LastOrDefault(d=>l.Source.Days[d].Type==Kind.Project)).DefaultIfEmpty().Max() is int last && last>0 ? last : r.Input.Length;
    public void Update(Result r) { Result=r; if(!ManualDate) Through=LastProject(r); }
    public DateTime Date(int day)=>Month.AddDays(day-1);
    public override string ToString()=>Label;
}
internal record Query(DateTime? From=null, DateTime? To=null, string Project="", string Id="", string Status="", string Search="", bool Full=false);
internal record Part(Period Period, Employee Person, Detail Line, string Id, string Link, int A, int B)
{
    public string Key => Line.Project.Text.Length==0?"（未定）":Line.Project.Text;
    public string Status => Line.External?"外派":Line.NonProject?"非项目":Key=="产假"?"产假":Person.End!=null?"离职":Person.Start!=0?"新入职":Person.Probation?"试用期":"在岗";
    public bool Matches(string status) => status switch {""=>true,"离职"=>Person.End!=null,"新入职"=>Person.Start!=0,"试用期"=>Person.Probation,_=>Status==status};
    public string Type => Line.External?"外派":Line.NonProject?"非项目":Key is "产假" or "（未定）"?Key:"内部";
    public Kind KindAt(int d) => Person.End==d?Kind.Departure:Line.Source.Days[d].Type;
    public bool Assigned(int d)=> Line.Source.Days[d].Type==Kind.Project;
    public bool Off(int d)=>Period.Input.Rest[d];
    public decimal Amount(int d)=>Line.Days[d].Amount??0;
    public decimal Sum {get;}=SumRange(Line,A,B);
    private static decimal SumRange(Detail line,int a,int b){decimal result=0;for(int d=a;d<=b;d++)result+=line.Days[d].Amount??0;return result;}
    public int Overtime => Enumerable.Range(A,B-A+1).Count(d=>Off(d)&&Assigned(d));
    public string Address(int day)=>$"{Period.Input.Sheet}!{ExcelOutput.Col(day+1)}{Line.Row}";
}
internal record Member(string Id,string Name,string Link,decimal Total,int Attendance,int Pending,int Assigned,int Extra,decimal Leave,int Training,int External,int Longest,string Projects,int Hires,int Exits);
internal record ProjectStat(string Project,string Type,decimal Total,int Count,int Days,int Extra,decimal Regular,int Workdays,decimal? Delta,string Comparison,int In,int Out);
internal record Trend(string Date,decimal Total,int Assigned,int Extra,int Training,int External,decimal Leave);
internal record ChangeInfo(decimal? Delta,string Label);
internal record TableData(string Name, string[] Titles, object?[][] Rows);

internal sealed class Analysis
{
    public readonly Period[] Months;
    public readonly List<Part> Parts=[];
    public readonly List<Issue> Issues=[];
    public readonly List<(string Id,string Name,DateTime Date,string From,string To,int Row)> Transfers=[];
    private readonly Dictionary<string,List<Part>> byProject = new(), byId = new();
    public readonly Dictionary<(DateTime,string),ChangeInfo> Changes=new();
    public Analysis(IEnumerable<Period> periods)
    {
        Months=periods.OrderBy(p=>p.Month).ToArray();
        var ids=new Dictionary<(DateTime,int),(string Name,string Id)>();
        foreach(var sequence in Months.SelectMany(m=>m.Result.Groups.Select(g=>(M:m,G:g))).GroupBy(x=>x.G.Person.Name))
        {
            var records=sequence.ToArray();
            bool conflict=records.GroupBy(x=>x.M.Month).Any(g=>g.Count()>1) || records.Skip(1).Any(x=>x.G.Person.Start!=0) || records.SkipLast(1).Any(x=>x.G.Person.End!=null);
            foreach(var (m,g) in records)
            {
                var p=g.Person;
                var manual=m.Links.GetValueOrDefault(p.Row,"");
                string id=manual!=""?$"手动/{p.Name.Length}/{p.Name}/{manual}":conflict?$"{m.Label}/{p.Row}":"姓名/"+p.Name;
                string link=manual!=""?"手动 · "+manual:conflict?$"待核对 · {m.Label} 行 {p.Row}":records.Length>1?"同名暂关联":"本月";
                if(conflict && manual=="" && records.Select(x=>x.M.Month).Distinct().Count()>1)
                    Issues.Add(new Issue("link",p.Row,0,0,"跨月重名或入离职冲突，暂不关联。","在人员校对中设置相同关联编号。", Level:"业务预警"){Month=m.Month,Sheet=m.Input.Sheet,Name=p.Name,Id=id});
                foreach(var row in p.Lanes) ids[(m.Month,row.Row)]=(p.Name,id);
                foreach(var l in g.Items)
                {
                    Part part=new(m,p,l,id,link,l.First,l.Last);
                    Parts.Add(part);
                    if(!byProject.TryGetValue(part.Key,out var project)) byProject[part.Key]=project=[];
                    if(!byId.TryGetValue(id,out var person)) byId[id]=person=[];
                    project.Add(part);person.Add(part);
                }
            }
        }
        Parts.Sort((a,b)=>{ int c=a.Period.Month.CompareTo(b.Period.Month);if(c==0)c=a.Line.Row.CompareTo(b.Line.Row);return c==0?a.A.CompareTo(b.A):c; });
        for(int j=0;j<Months.Length;j++)
        {
            var m=Months[j];
            foreach(var i in m.Result.Issues)
            {
                var person=ids.GetValueOrDefault((m.Month,i.Row));
                Issues.Add(i with { Month=m.Month,Sheet=m.Input.Sheet,Name=person.Name??"",Id=person.Id??"" });
            }
            if(j>0 && Months[j-1].Month.AddMonths(1)==m.Month) Compare(Months[j-1],m);
        }
        foreach(var lines in byId.Values)
        {
            CheckRuns(lines);
            for(int i=1;i<lines.Count;i++)
            {
                var a=lines[i-1];var b=lines[i];
                if(a.Key==b.Key||a.Period.Date(a.B).AddDays(1)!=b.Period.Date(b.A))continue;
                if(a.Period==b.Period?a.Line.Row!=b.Line.Row:a.Person.Lanes.Count!=1||b.Person.Lanes.Count!=1)continue;
                Transfers.Add((b.Id,b.Person.Name,b.Period.Date(b.A),a.Key,b.Key,b.Line.Row));
            }
        }
    }
    private void CheckRuns(List<Part> lines)
    {
        int threshold=lines[0].Period.Input.Options.Streak;
        if(threshold==0)return;
        var dates=new SortedDictionary<DateTime,Part>();
        foreach(var l in lines) for(int d=l.A;d<=Math.Min(l.B,l.Period.Through);d++) if(l.Assigned(d)) dates.TryAdd(l.Period.Date(d),l);
        DateTime start=default,last=default;
        void Emit()
        {
            if(last==default || (last-start).Days+1<threshold) return;
            var p=dates[last];
            Issues.Add(new Issue("run",p.Line.Row,start.Month==last.Month&&start.Year==last.Year?start.Day:1,last.Day,
                $"{start:yyyy-MM-dd} 至 {last:yyyy-MM-dd} 连续排班 {(last-start).Days+1} 天。","核对休息安排。",p.Line.Source.Days[last.Day].Text,"","业务预警"){Month=p.Period.Month, Sheet=p.Period.Input.Sheet,Name=p.Person.Name,Id=p.Id});
        }
        foreach(var date in dates.Keys) { if((date-last).Days!=1 || last==default) {Emit();start=date;} last=date; }
        Emit();
    }
    private void Compare(Period prev,Period now)
    {
        static int[] Days(Period m)=>m.Input.Dates.Where(d=>!m.Input.Rest[d]&&d<=m.Through).ToArray();
        var a=Days(prev); var b=Days(now); int n=Math.Min(a.Length,b.Length);
        if(n==0) return;
        static (bool Complete,Dictionary<string,decimal> Totals) Sum(Period m,int last)
        {
            bool[] filled=new bool[last+1]; Dictionary<string,decimal> totals=new();
            foreach(var l in m.Result.Lines) for(int d=l.First;d<=Math.Min(l.Last,last);d++)
            {
                if(m.Input.Rest[d]) continue;
                filled[d] |= l.Source.Days[d].Type==Kind.Project;
                if(l.External||l.NonProject||l.Project.Text is "" or "产假") continue;
                totals[l.Project.Text]=totals.GetValueOrDefault(l.Project.Text)+(l.Days[d].Amount??0);
            }
            return (Enumerable.Range(1,last).All(d=>m.Input.Rest[d]||filled[d]),totals);
        }
        var old=Sum(prev,a[n-1]);var current=Sum(now,b[n-1]);
        foreach(string project in old.Totals.Keys.Union(current.Totals.Keys))
        {
            decimal x=old.Totals.GetValueOrDefault(project), y=current.Totals.GetValueOrDefault(project);
            decimal? delta=!current.Complete||!old.Complete||x==0?null:(y-x)/x;
            string label=!current.Complete||!old.Complete?"排班不全":x==0?"新增 / 基数为零":$"{delta:+0.0%;-0.0%;0%} · 前 {n} 工作日";
            Changes[(now.Month,project)]=new(delta,label);
            if(delta.HasValue && now.Input.Options.Change>0 && Math.Abs(delta.Value*100)>=now.Input.Options.Change)
                Issues.Add(new Issue("change",0,1,b[n-1],$"{project} 日均投入变化 {label}。",$"上月 {x/n:0.##}，本月 {y/n:0.##} 人天，核对项目调配。",Project:project,Level:"业务预警"){Month=now.Month,Sheet=now.Input.Sheet});
        }
    }
    public Report View(Query q,CancellationToken ct=default)
    {
        var months=Months.Where(m=>(q.From==null||m.Date(m.Input.Length)>=q.From)&&(q.To==null||m.Month<=q.To)).ToArray();
        var list=new List<Part>();
        var source=q.Id!=""?byId.GetValueOrDefault(q.Id)??[]:q.Project!=""?byProject.GetValueOrDefault(q.Project)??[]:Parts;
        foreach(var p in source)
        {
            ct.ThrowIfCancellationRequested();
            if((q.Project!=""&&q.Project!=p.Key)||!p.Matches(q.Status))continue;
            if(q.Search!=""&&!p.Person.Name.Contains(q.Search,StringComparison.OrdinalIgnoreCase)&&!p.Key.Contains(q.Search,StringComparison.OrdinalIgnoreCase)&&p.Line.Row.ToString()!=q.Search)continue;
            int a=p.A,b=Math.Min(p.B,q.Full?p.Period.Input.Length:p.Period.Through);
            if(q.From.HasValue)a=Math.Max(a,(q.From.Value-p.Period.Month).Days+1);
            if(q.To.HasValue)b=Math.Min(b,(q.To.Value-p.Period.Month).Days+1);
            if(b>=a)list.Add(a==p.A&&b==p.B?p:new(p.Period,p.Person,p.Line,p.Id,p.Link,a,b));
        }
        var keys=list.Select(p=>(p.Period.Month,p.Id)).ToHashSet();
        bool filter=q.Id!=""||q.Search!=""||q.Status!="";
        var dates=months.Select(m=>m.Month).ToHashSet();
        var issues=Issues.Where(i=>dates.Contains(i.Month)&&(!filter||keys.Contains((i.Month,i.Id)))&&
            (q.Project==""||i.Project==q.Project||i.Project==""&&keys.Contains((i.Month,i.Id)))&&
            (i.First==0||((q.From==null||i.Month.AddDays(i.Last-1)>=q.From)&&(q.To==null||i.Month.AddDays(i.First-1)<=q.To)))).ToArray();
        return new(this,months,list,issues,q,ct);
    }
}
