using System.Diagnostics;
using DocumentFormat.OpenXml.Spreadsheet;
using static GpOutput.ExcelOutput;

namespace GpOutput;
// No workbook paths are accepted by the screenshot or benchmark commands.
internal static class Demo
{
    static readonly string[] Names=["星河计划","远山","青屿","灯塔","晨光","白帆","海盐","内培","培训班","待岗"];
    static readonly string[] Colors=["CBE3FF","ACE5D7","ECD9FF","FFE5B1","B1E6FF","F9CCC5","D2EADF","FFC9C7","FFF4B0","E4E6ED"];
    static void Write(string file,DateTime month,int size)
    {
        var data=new SheetData();var styles=new Styles();var header=new Row {RowIndex=1};data.Append(header);
        header.Append(Text(1,1,"姓名"));int n=DateTime.DaysInMonth(month.Year,month.Month);
        bool Off(int d)=>month.AddDays(d-1).DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
        for(int d=1;d<=n;d++)header.Append(Number(1,d+1,(decimal)month.AddDays(d-1).ToOADate(),styles.Get(Off(d)?Rules.Gray:Rules.White,date:true)));
        for(int i=1;i<=size;i++)
        {
            int row=i+1;var line=new Row{RowIndex=(uint)row};data.Append(line);
            bool hire=i==3&&month.Month==10,exit=i==8&&month.Month==12;
            line.Append(Text(row,1,$"成员 {i:000}",styles.Get(i%12==1?Rules.Amber:Rules.White,hire?"008000":"000000")));
            for(int d=1;d<=n;d++)
            {
                if(hire&&d<6||exit&&d>18)continue;
                if(exit&&d==18){line.Append(Text(row,d+1,"离职 · 截止12:00"));continue;}
                if(Off(d)&&(month.AddDays(d-1).DayOfWeek!=DayOfWeek.Saturday||(i+d)%4!=0))continue;
                if((i+month.Month+d*2)%137==0 || (i==7&&d==9))continue;
                int code=(i%23) switch {0=>7,19=>8,21=>9,_=>i%7};
                if(i%11==0&&d>13)code=1;
                if(i==6)code=7;
                if(month.Month==12&&code==5&&i%3!=0)code=0;
                string v=(i*5+d+month.Month)%39==0?"请假":(i+3*d)%59==0?"请假0.5":Names[code];
                line.Append(Text(row,d+1,v,styles.Get(Colors[code])));
            }
        }
        WriteBook(file,"演示排班",styles,new Worksheet(data));
    }
    internal static Period[] Data(int size=80,int count=3,Action<string[]>? run=null)
    {
        string dir=Directory.CreateTempSubdirectory("GpDemo-").FullName;
        try
        {
            var paths=Enumerable.Range(0,count).Select(i=>{
                var month=new DateTime(2026,12,1).AddMonths(i+1-count);
                string path=Path.Combine(dir,$"演示排班-{month:yyyy-MM}.xlsx");Write(path,month,size);return path;
            }).ToArray();
            if(run!=null){run(paths);return [];}
            return paths.Select(file=>new Period(Rules.Calculate(ExcelInput.Read(file)),Path.GetFileName(file))).ToArray();
        }
        finally {Directory.Delete(dir,true);}
    }
    internal static string Measure()
    {
        var metrics=new List<string>();
        Data(500,12,files=>{
            Period Import(string path)=>new(Rules.Calculate(ExcelInput.Read(path)),path);
            var sw=Stopwatch.StartNew();var one=new Analysis([Import(files[0])]).View(new());
            metrics.Add($"1 x 500 import + overview: {sw.ElapsedMilliseconds} ms");
            if(one.People.Length!=500)throw new InvalidDataException("Benchmark size mismatch");
            sw.Restart();var analysis=new Analysis(files.Select(Import));var all=analysis.View(new());
            metrics.Add($"12 x 500 import + overview: {sw.ElapsedMilliseconds} ms");
            var times=new List<double>();
            for(int i=0;i<60;i++)
            {
                sw.Restart();var q=(i%3) switch {0=>new Query(Project:Names[i%7]),1=>new Query(Search:$"成员 {i+1:000}"),_=>new Query(From:analysis.Months[i%12].Month)};
                var view=analysis.View(q);_ = view.MemberTable();_ = view.ProjectTable();times.Add(sw.Elapsed.TotalMilliseconds);
            }
            metrics.Add($"Filter P95 (60 mixed queries + summary tables): {times.Order().ElementAt(56):0.0} ms");
            foreach(string ext in new[]{"html","xlsx"})
            {
                sw.Restart();Reports.Save(all,files[0]+"."+ext);metrics.Add($"{ext} export: {sw.ElapsedMilliseconds} ms");
            }
            metrics.Add($"Peak working set (includes fixture setup): {Process.GetCurrentProcess().PeakWorkingSet64/1048576} MiB");
        });
        return string.Join(Environment.NewLine,metrics);
    }
}
