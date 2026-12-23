namespace GpOutput;

internal static class FeatureTests
{
    public static void Run(string tmp, string input, string sample, Action<bool,string> expect)
    {
        var rules = new Preferences();
        expect(rules.Matches("首期培训班").Length == 2 && rules.Matches("内部待岗").Length == 1, "Substring matches and overlapping keywords");
        var file = Path.Combine(tmp,"settings.json");
        var custom = rules with { Keywords = ["培训", "外派", "内培", "竹", " 竹 ", ""] };
        custom.Save(file);
        custom = Preferences.Load(file);
        expect(custom.Keywords.Length == 4 && custom.Streak == 6 && custom.Change == 30, "Portable rules round trip, duplicate cleanup");
        var model = ExcelInput.Read(input,sample);
        model.Options = custom;
        var x = Rules.Calculate(model);
        var line = x.Groups.Single(g=>g.Person.Row==3).Items[0];
        expect(line.Total == 0 && line.Days[2].Amount == 0 && line.Days[3].Amount == 0 && x.Issues.Any(i=>i.Row==3 && i.Code=="zeroExit"), "Custom nonproject covers half leave and departure with warning");
        expect(x.Groups.Single(g=>g.Person.Row==6).Items[0].Days[1].Amount==null && x.Issues.Any(i=>i.Code=="collision"), "External remains blank on keyword collision");
        model.Options = rules;
        var month = new Period(Rules.Calculate(model), input, sample) { Through=model.Length };
        var analysis = new Analysis([month]);
        var all = analysis.View(new());
        expect(all.Total==month.Result.Total && all.Attendance==month.Result.Attendance && all.People.Length==12, "Dashboard full month reconciles to conversion");
        var side = analysis.View(new(Project:"高原"));
        expect(side.Total==3 && side.People.Length==1 && side.Parts.Count==1, "Project selection excludes other parallel lanes");
        expect(analysis.View(new(From:model.Month.AddDays(6),To:model.Month.AddDays(6),Search:"示例甲")).Total==1,"Date and name intersection");
        expect(all.People.Count(p=>p.Name=="同名")==2 && all.Issues.Any(i=>i.Code=="namesake"), "Namesakes distinct by GP row");
        var periods=Demo.Data(24);
        var multi=new Analysis(periods.Reverse());var overview=multi.View(new());
        expect(overview.People.Length==24 && overview.Monthly.Length==3 && overview.Months[0].Month.Month==10,"Cross-month name matching and chronological order");
        expect(overview.Monthly.Sum(t=>t.Total)==overview.Total && overview.Total==overview.Projects.Sum(p=>p.Total) && overview.Leave==overview.Daily.Sum(t=>t.Leave), "Daily, monthly and project reconciliation");
        expect(multi.Issues.Any(i=>i.Code=="change") && multi.Issues.Any(i=>i.Code=="run") && overview.Transfers.Count>0,"Comparable workday alerts, consecutive scheduling and project transfers");
        overview.RestrictIssues("业务预警","change");
        expect(overview.Alerts>0 && overview.Issues.All(i=>i.Code=="change") && overview.Caption.EndsWith($"需核对 {overview.Alerts} 项"),"Export confirmation uses filtered warning count");
        periods[0].Links[2]="01";
        expect(new Analysis(periods).View(new()).People.Length==25,"Manual identity split");
        foreach(var m in periods){m.Links[2]="01";m.Input.Options=new Preferences{Streak=0,Change=0};}
        var joined=new Analysis(periods).View(new());
        expect(joined.People.Length==24 && !joined.Issues.Any(i=>i.Code is "run" or "change"),"Manual identity merge and disabled thresholds");
        var html = Path.Combine(tmp,"report.html"); var xlsx=Path.Combine(tmp,"report.xlsx");
        Reports.Save(all,html); Reports.Save(side,xlsx);
        expect(File.ReadAllText(html).Contains("<svg") && File.ReadAllText(html).Contains("示例甲"),"Embedded interactive report");
        bool canceled=false;
        try{Reports.Save(side,html,true,new CancellationToken(true));}catch(OperationCanceledException){canceled=true;}
        expect(canceled && File.ReadAllText(html).Contains("示例甲"),"Cancellation preserves prior output");
        var special=ExcelInput.Read(input,sample);
        var row=special.People[0].Lanes[0];
        row.Days[7]=new Entry("</script><b>演示</b>");
        var unusual=new Analysis([new Period(Rules.Calculate(special),input)]);
        var unsafeHtml=Path.Combine(tmp,"demo.html");
        Reports.Save(unusual.View(new()),unsafeHtml);
        string text=File.ReadAllText(unsafeHtml);
        expect(!text.Contains("</script><b>") && text.Contains(@"\u003C/script\u003E") && text.Contains("connect-src 'none'"),"HTML special characters and offline policy");
        var empty=analysis.View(new(Search:"不存在的姓名"));
        Reports.Save(empty,Path.Combine(tmp,"empty.xlsx"));
        expect(empty.Total==0&&empty.People.Length==0&&empty.Issues.Length==0,"No matching rows export safely");
        bool protectedFile=false;
        try{Reports.Save(all,sample,true);}catch(IOException){protectedFile=true;}
        expect(protectedFile,"Analysis refuses to overwrite reference");
        var late=Demo.Data(6,1).Single();late.Through=9;
        var partial=new Analysis([late]);
        expect(partial.View(new()).Daily.Length==9 && partial.View(new(Full:true)).Daily.Length==31 && partial.View(new(Full:true)).Attendance==late.Result.Attendance,"Analysis cutoff keeps full conversion intact");
        using var book=DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(xlsx,false);
        expect(!new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(book).Any(),"Full Excel report schema");
        expect(book.WorkbookPart!.WorksheetParts.Count()>=7 && book.WorkbookPart.WorksheetParts.Any(p=>p.DrawingsPart?.ChartParts.Count()>=2), "Native Excel dashboard charts and drilldowns");
    }
}
