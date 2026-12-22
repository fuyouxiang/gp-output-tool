using System.Globalization;
using System.Text.RegularExpressions;

namespace GpOutput;

internal record Entry(string Text = "", string Fill = "FFFFFF", string Ink = "000000");
internal record Lane(int Row, Entry[] Days);
internal record Employee(int Row, string Name, List<Lane> Lanes)
{
    // 0 = already employed at the start of the month. null = new hire, date unknown.
    public int? Start { get; set; } = 0;
    public int? End { get; set; }
    public string Cutoff { get; set; } = "";
    public bool Probation { get; set; }
    public DateTime? PriorHire { get; set; }
    public Entry Fallback { get; set; } = new();
    public bool HasProject => Lanes.Any(l => l.Days.Any(c => Rules.Classify(c.Text) == Kind.Project));
}
internal record Schedule(DateTime Month, string Sheet, bool[] Rest, List<Employee> People, List<string> Notes)
{
    public bool ZeroAtSix { get; set; }
    public int Length => Rest.Length - 1;
    public IEnumerable<int> Dates => Enumerable.Range(1, Length);
    public int Workdays => Dates.Count(d => !Rest[d]);
}
internal record Day(decimal? Amount, string Fill);
internal record Detail(int Row, string Name, Entry Project, string NameFill, Day[] Days, int Overtime)
{
    public decimal Total => Days.Sum(d => d.Amount ?? 0);
    public bool External => Rules.External(Project.Text);
}
internal record Summary(Employee Person, List<Detail> Items, int? Attendance);
internal record Result(Schedule Input, List<Summary> Groups, List<string> Warnings)
{
    public IEnumerable<Detail> Lines => Groups.SelectMany(g => g.Items);
    public decimal Total => Lines.Sum(l => l.Total);
    public int Attendance => Groups.Sum(g => g.Attendance ?? 0);
    public int Pending => Groups.Count(g => !g.Attendance.HasValue);
    public string Caption => $"{Input.Month:yyyy年M月}    {Input.Workdays} 个工作日    {Groups.Count} 人 / {Lines.Count()} 行    内部产出 {Total:0.#}    应出勤 {Attendance} 人天" + (Pending == 0 ? "" : $"（另有 {Pending} 人待定）");
}
internal enum Kind { Empty, Project, FullLeave, HalfLeave, Departure, Note }

internal static partial class Rules
{
    public const string Blue = "C7ECFF", Green = "C3EAD5", Red = "FF0000", Pink = "FFC9C7",
        Yellow = "FFFF00", Amber = "FFC000", Gray = "BFBFBF", White = "FFFFFF", Duplicate = "DE322C";
    public static bool External(string p) => p is "DF-外派" or "FL外派" or "CFM-外派" or "CODM-外派";
    public static bool Training(string p) => p is "培训班" or "内培";
    public static bool HireInk(string ink) => ink is "277C4F" or "00B050" or "008000" or "008C45";
    public static bool TrialColor(string fill) => fill is Amber or "FFA500" or "FF9900" or "F4B183";
    public static bool InTrial(DateTime hire, DateTime month) => hire <= month && hire.AddMonths(3) > month;
    public static Kind Classify(string text)
    {
        if (text.Length == 0) return Kind.Empty;
        string s = text.Replace(" ", "").Replace("　", "");
        if (s.StartsWith("离职")) return Kind.Departure;
        if (s.StartsWith("请假") || s.StartsWith("产假"))
            return s.Contains("0.5") || s.Contains("半天") ? Kind.HalfLeave : Kind.FullLeave;
        if (s.StartsWith("薪资") || s.StartsWith("工资截止") || s.StartsWith("备注") || s.Contains("正式人力") ||
            s.StartsWith("转项目") || s.StartsWith("调项目") || s is "休息" or "休" or "调休" or "-" or "—") return Kind.Note;
        return Kind.Project;
    }

    [GeneratedRegex(@"(?<!\d)([01]?\d|2[0-3])\s*(?:[:：]\s*([0-5]\d)|点(?:([0-5]?\d)分?)?)(?!\d)")]
    private static partial Regex Hour();
    public static string ParseTime(string text)
    {
        var m = Hour().Match(text);
        if (!m.Success) return "";
        int minutes = int.TryParse(m.Groups[2].Value + m.Groups[3].Value, out int v) ? v : 0;
        return $"{int.Parse(m.Groups[1].Value):00}:{minutes:00}";
    }
    public static decimal? Prorate(string cutoff, bool zeroAtSix = false)
    {
        if (!TimeOnly.TryParseExact(cutoff, "HH:mm", CultureInfo.InvariantCulture, DateTimeStyles.None, out var t)) return null;
        if (zeroAtSix && t == new TimeOnly(18, 0)) return 0m;
        decimal hours = t.Hour + t.Minute / 60m;
        // Interpolate between the agreed 09:00, 12:00 and 18:00 amounts.
        decimal amount = hours <= 12m ? (hours - 9m) / 10m : 0.3m + (hours - 12m) * 0.7m / 6m;
        return decimal.Round(Math.Clamp(amount, 0, 1), 1, MidpointRounding.AwayFromZero);
    }
    public static void Infer(Employee p, Entry name, List<string> notes)
    {
        var events = p.Lanes.SelectMany(l => l.Days.Select((c, d) => (c, d, l)))
            .Where(e => Classify(e.c.Text) is not (Kind.Empty or Kind.Note)).OrderBy(e => e.d).ToArray();
        if (HireInk(name.Ink) || (events.Length != 0 && events.Any(e => e.d == events[0].d && HireInk(e.c.Ink))))
            p.Start = events.Length == 0 ? null : events[0].d;
        p.Probation = TrialColor(name.Fill);
        foreach (var (c, d, l) in events.Where(e => Classify(e.c.Text) == Kind.Departure))
        {
            if (p.End.HasValue && p.End != d) { notes.Add($"GP 第 {p.Row} 行存在多个离职日，暂取最早日期。"); continue; }
            p.End = d;
            string next = d + 1 < l.Days.Length ? l.Days[d + 1].Text : "";
            string time = ParseTime(c.Text);
            if (time.Length == 0 && (next.Contains("薪资") || next.Contains("截止") || next.Contains("工资"))) time = ParseTime(next);
            if (time.Length != 0) p.Cutoff = time;
        }
        if (events.Length > 0 && !p.HasProject && events.Any(e => e.c.Text.Contains("产假")))
            p.Fallback = new("产假", Amber);
    }
    private static string Fill(Employee p, string project) => p.End != null ? Red : External(project) ? Blue :
        p.Start != 0 ? Green : project == "培训班" ? Yellow : project == "内培" ? Pink : p.Probation ? Amber : White;

    // A leave belongs to the previous project, or the first project if leave precedes it.
    // Start a new segment on every transition, including A → B → A.
    private static List<Detail> Split(Schedule s, Employee p, Lane lane, List<string> warnings)
    {
        var cells = lane.Days;
        int first = Math.Max(p.Start ?? 1, 1), last = p.End ?? s.Length;
        bool HasProject(int d) => Classify(cells[d].Text) == Kind.Project;
        var projects = s.Dates.Where(d => d >= first && d <= last && HasProject(d)).ToArray();
        var starts = projects.Where((d, i) => i == 0 || cells[d].Text != cells[projects[i - 1]].Text).ToList();
        if (starts.Count == 0) starts.Add(first);
        if (s.Dates.Any(d => (d < first || d > last) && HasProject(d))) warnings.Add($"GP 第 {lane.Row} 行在任职日期外有排班，已忽略。");
        var lines = new List<Detail>();
        for (int i = 0; i < starts.Count; i++)
        {
            int a = i == 0 ? first : starts[i], b = i + 1 == starts.Count ? last : starts[i + 1] - 1;
            var project = projects.Length == 0 ? p.Fallback : cells[starts[i]];
            if (projects.Length != 0)
            {
                var shades = projects.Where(d => d >= a && d <= b).GroupBy(d => cells[d].Fill)
                    .OrderByDescending(g => g.Count()).ThenByDescending(g => g.Last()).ToArray();
                project = project with { Fill = shades[0].Key };
                if (shades.Length > 1) warnings.Add($"GP 第 {lane.Row} 行的「{project.Text}」有多种底色，采用最常用的 #{project.Fill}，次数相同取最后出现的颜色。");
            }
            string key = project.Text;
            if (key == "") warnings.Add($"GP 第 {lane.Row} 行没有项目，项目格保留空白。可在人员校对中补填。");
            bool ext = External(key), training = Training(key);
            int overtime = 0;
            var days = new Day[s.Length + 1];
            for (int d = 0; d <= s.Length; d++)
            {
                bool active = a <= d && d <= b;
                string color = ext ? Blue : !active || s.Rest[d] ? Gray : White;
                decimal? value = null;
                var kind = Classify(cells[d].Text);
                if (active && s.Rest[d] && kind == Kind.Project) overtime++;
                if (active && !ext)
                {
                    if (p.End == d)
                    {
                        value = training ? 0 : Prorate(p.Cutoff, s.ZeroAtSix);
                        if (value == null) warnings.Add($"GP 第 {lane.Row} 行离职截止时间待补，离职日的产出暂空。应出勤按当天在职计算。");
                        color = Red;
                    }
                    else if (kind is Kind.FullLeave or Kind.HalfLeave)
                    {
                        value = kind == Kind.HalfLeave && !training ? 0.5m : 0;
                        color = Amber;
                    }
                    else if (kind == Kind.Project) value = training ? 0 : 1;
                    if (p.Start == d && p.End != d) color = Green;
                }
                days[d] = new(value, color);
            }
            lines.Add(new(lane.Row, p.Name, project, Fill(p, key), days, overtime));
        }
        return lines;
    }
    public static Result Calculate(Schedule s)
    {
        var warnings = new List<string>(s.Notes);
        var empty = s.Dates.Where(d => !s.Rest[d] && s.People.All(p => p.Lanes.All(l => Classify(l.Days[d].Text) != Kind.Project))).ToArray();
        if (empty.Length > 0) warnings.Insert(0, $"{s.Month.Month} 月 {string.Join("、", empty)} 日没有项目排班。缺排班处留空，明确请假按规则处理，应出勤仍计工作日。");
        var groups = new List<Summary>();
        foreach (var p in s.People)
        {
            if (p.Start < 0 || p.Start > s.Length || p.End < 1 || p.End > s.Length || p.Start > p.End)
                throw new InvalidDataException($"请核对 GP 第 {p.Row} 行的入职日和离职日。");
            if (!p.Start.HasValue) warnings.Add($"GP 第 {p.Row} 行入职日期未知，应出勤留空，请在人员校对中补填。");
            var byLane = p.Lanes.Select(l => Split(s, p, l, warnings)).ToList();
            int regular = s.Dates.Count(d => !s.Rest[d] && d >= (p.Start ?? 1) && d <= (p.End ?? s.Length));
            int? attendance = p.Start == null ? null : regular + byLane.Max(items => items.Sum(l => l.Overtime));
            groups.Add(new(p, byLane.SelectMany(x => x).ToList(), attendance));
        }
        return new(s, groups, warnings);
    }
}
