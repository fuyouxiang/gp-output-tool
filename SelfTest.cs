using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using static GpOutput.ExcelOutput;

namespace GpOutput;

// All data in this file are invented. No real workbook or Excel installation is needed.
internal static class SelfTest
{
    private static void Fixture(string path, DateTime month, bool sample = false)
    {
        var data = new SheetData(); var styles = new Styles(); var sheet = new Worksheet(data);
        var header = new Row { RowIndex = 1 }; data.Append(header);
        int n = DateTime.DaysInMonth(month.Year, month.Month);
        for (int d = 1; d <= n; d++)
        {
            var date = month.AddDays(d - 1);
            bool off = date.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
            header.Append(Number(1, d + (sample ? 2 : 1), (decimal)date.ToOADate(), styles.Get(off ? Rules.Gray : Rules.White, date: true)));
        }
        Row Add(int r, string name, string bg = Rules.White, string fg = "000000")
        {
            Row row = new() { RowIndex = (uint)r }; data.Append(row);
            if (name != "") row.Append(Text(r, 1, name, styles.Get(bg, fg)));
            return row;
        }
        void Put(Row row, int d, string project, string fill = "ACD8E7", string ink = "000000")
            => row.Append(Text((int)row.RowIndex!.Value, d + 1, project, styles.Get(fill, ink)));
        if (sample)
        {
            var example = Add(2, "示例辛", Rules.Green); Put(example, 1, "云杉", "FAE380"); Put(example, 2, "999");
            WriteBook(path, "参考", styles, sheet); return;
        }
        var a = Add(2, "示例甲", Rules.Amber, "00B050");
        for (int d = 7; d <= n; d++)
            if (d == 26 || month.AddDays(d - 1).DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday)) Put(a, d, d == 28 ? "请假" : "松林");
        var b = Add(3, "示例乙"); Put(b, 1, "竹林"); Put(b, 2, "请假0.5"); Put(b, 3, "离职"); Put(b, 4, "薪资截止12:00");
        var c = Add(4, "示例丙"); Put(c, 1, "内培"); Put(c, 2, "离职"); Put(c, 3, "薪资截止18:00");
        var e = Add(5, "示例丁"); Put(e, 1, "培训班", "FFDDAA", "277C4F"); Put(e, 2, "晴空"); Put(e, 5, "晴空"); Put(e, 6, "正式人力"); Put(e, 7, "培训班");
        var f = Add(6, "示例戊"); Put(f, 1, "DF-外派"); Put(f, 5, "DF-外派"); Put(f, 7, "请假");
        var h = Add(7, "示例己"); Put(h, 1, "湖畔"); Put(h, 5, "湖畔");
        var k = Add(8, ""); Put(k, 1, "高原"); Put(k, 12, "高原"); Put(k, 19, "高原");
        var m = Add(9, "示例庚", Rules.Amber); Put(m, 1, "请假（产假）"); Put(m, 2, "产假");
        Add(10, "示例辛", Rules.Yellow, "277C4F");
        var q = Add(11, "同名"); Put(q, 1, "青松", "FFF000"); Put(q, 2, "青松", "123456"); Put(q, 3, "离职"); Put(q, 4, "薪资截止18：00");
        var w = Add(12, "同名"); Put(w, 1, "竹林"); Put(w, 2, "请假"); Put(w, 3, "竹林");
        var x = Add(13, "示例壬"); Put(x, 1, "培训班"); Put(x, 2, "内培");
        var z = Add(14, "示例癸"); Put(z, 1, "=1+1"); Put(z, 2, "离职");
        Add(15, "离职："); Add(16, "历史记录");
        sheet.Append(new MergeCells(new MergeCell { Reference = "A7:A8" }));
        WriteBook(path, "排班", styles, sheet);
    }
    public static string Run()
    {
        var lines = new List<string>();
        void Expect(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException("FAIL " + message);
            lines.Add("PASS  " + message);
        }
        string tmp = Directory.CreateTempSubdirectory("GpOutput-").FullName;
        try
        {
            var date = new DateTime(2026, 12, 1); string input = Path.Combine(tmp, "排班.xlsx"), sample = Path.Combine(tmp, "样表.xlsx"), output = Path.Combine(tmp, "产出.xlsx");
            Fixture(input, date); Fixture(sample, date, true);
            var s = ExcelInput.Read(input, sample); var result = Rules.Calculate(s);
            Summary Group(int r) => result.Groups.Single(g => g.Person.Row == r);
            Detail One(int r) => Group(r).Items.Single();
            Expect(s.Month == date && s.Workdays == 23 && result.Groups.Count == 12 && result.Lines.Count() == 16, "Month, header, ordering, merged name and history boundary");
            Expect(Group(2).Attendance == 20 && One(2).Total == 19 && One(2).Days[28] == new Day(0, Rules.Amber), "Start 7, overtime 26, leave 28 gives 20 workdays and 19 output");
            Expect(One(2).NameFill == Rules.Green && One(2).Days[7] == new Day(1, Rules.Green) && One(2).Days[26] == new Day(1, Rules.Gray), "New hire and overtime fills");
            Expect(One(3).Total == 1.8m && One(3).Days[2] == new Day(0.5m, Rules.Amber) && One(3).Days[3] == new Day(0.3m, Rules.Red) && Group(3).Attendance == 3, "Half day and noon departure");
            Expect(One(4).Total == 0 && One(4).NameFill == Rules.Red && Group(4).Attendance == 2, "Training and departure precedence");
            Expect(Group(5).Items.Count == 3 && Group(5).Items[1].Total == 2 && Group(5).Attendance == 24 && Group(5).Items[0].NameFill == Rules.Green, "A to B to A, note excluded, green schedule ink");
            Expect(One(6).Days.Skip(1).All(d => d == new Day(null, Rules.Blue)) && Group(6).Attendance == 24, "External blank cells and overtime");
            Expect(new[] { "DF-外派", "FL外派", "CFM-外派", "CODM-外派" }.All(Rules.External) && !Rules.External("内部"), "Four external aliases");
            Expect(Group(7).Items.Count == 2 && Group(7).Attendance == 25, "Parallel assignments use maximum attendance");
            Expect(One(9).Project.Text == "产假" && One(9).Total == 0 && One(9).NameFill == Rules.Amber, "Maternity leave only and probation");
            Expect(!Rules.InTrial(new DateTime(2026, 9, 1), date) && Rules.InTrial(new DateTime(2026, 9, 2), date), "Exact three-calendar-month probation boundary");
            Expect(One(10).Project == new Entry("云杉", "FAE380") && Group(10).Attendance == null && One(10).Total == 0 && One(10).Days.All(d => d.Amount == null), "Reference project only, unknown start remains pending");
            Expect(One(11).Project.Fill == "123456" && One(11).Total == 3 && One(11).Days[3].Amount == 1 && One(12).Total == 2, "Tie on colors, full-day exit and same-name employees");
            Expect(Group(13).Items.Select(l => l.NameFill).SequenceEqual([Rules.Yellow, Rules.Pink]) && Group(13).Items.All(l => l.Total == 0), "Training categories and priority");
            Expect(One(14).Days[2].Amount == null && result.Warnings.Any(x => x.Contains("截止时间待补")), "Missing cutoff remains blank");
            Expect(Rules.Prorate("09:00") == 0 && Rules.Prorate("15:00") == 0.7m && Rules.Prorate("18:00") == 1 && Rules.Prorate("23:00") == 1, "Departure interpolation and bounds");
            s.ZeroAtSix = true;
            var alternative = Rules.Calculate(s);
            Expect(alternative.Total == result.Total - 1 && alternative.Attendance == result.Attendance &&
                alternative.Lines.Single(l => l.Row == 11).Days[3] == new Day(0, Rules.Red) &&
                alternative.Lines.Single(l => l.Row == 3).Days[3].Amount == 0.3m, "Optional zero at 18:00 preserves attendance and noon output");
            s.ZeroAtSix = false;
            Save(result, output);
            using (var doc = SpreadsheetDocument.Open(output, false))
            {
                var sheet = doc.WorkbookPart!.WorksheetParts.Single().Worksheet!;
                var cells = sheet.Descendants<Cell>().ToDictionary(c => c.CellReference!.Value!);
                var pane = sheet.Descendants<Pane>().Single();
                Expect(pane.TopLeftCell?.Value == "C2" && sheet.Descendants<MergeCell>().Count() == 3, "Freeze rows and columns, group attendance");
                Expect(cells["AH2"].CellFormula?.Text == "SUM(C2:AG2)" && cells["AH2"].CellValue?.Text == "19" && cells["AI2"].CellValue?.Text == "20", "Reopen Excel formulas, cache and attendance");
                Expect(sheet.Descendants<CellFormula>().Count() == 16 && cells["B17"].InlineString?.InnerText == "=1+1", "Input text never executed as formulas");
            }
            bool blocked = false; try { Save(result, output); } catch (IOException) { blocked = true; }
            Expect(blocked, "Command conversion refuses to overwrite files");
            s.Rest[26] = false; s.Rest[8] = true; s.People[0].Start = 8;
            Expect(Rules.Calculate(s).Groups[0].Attendance == 19, "Manual calendar and joining date correction");
            string feb = Path.Combine(tmp, "feb.xlsx"); Fixture(feb, new DateTime(2028, 2, 1));
            var leap = ExcelInput.Read(feb); Expect(leap.Length == 29 && leap.Workdays == 21, "Leap February and dynamic width");
            string febOut = Path.Combine(tmp, "febOut.xlsx"); Save(Rules.Calculate(leap), febOut);
            using (var doc = SpreadsheetDocument.Open(febOut, false))
                Expect(doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<CellFormula>().First().Text == "SUM(C2:AE2)", "Leap-year formula boundaries");
            bool rejected = false; try { ExcelInput.Read(feb, sample); } catch (InvalidDataException) { rejected = true; }
            Expect(rejected, "Reference month mismatch rejected");
            FeatureTests.Run(tmp, input, sample, Expect);
#if WINDOWS
            MainWindow.SmokeTest(input, sample, result.Lines.Count());
            Expect(true, "Windows GUI startup, populated preview, filter, warnings and export control");
#endif
            return string.Join(Environment.NewLine, lines) + Environment.NewLine + $"{lines.Count} checks passed";
        }
        finally { Directory.Delete(tmp, true); }
    }
}
