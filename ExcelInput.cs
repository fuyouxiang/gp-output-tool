using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace GpOutput;

internal static class ExcelInput
{
    private static int Number(string address)
    {
        int result = 0;
        foreach (char c in address)
            if (c is >= 'A' and <= 'Z') result = 26 * result + c - 'A' + 1;
        return result;
    }
    private sealed class Palette
    {
        private static readonly string[] Indexed = ("000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF " +
            "000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 " +
            "9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF " +
            "00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 " +
            "003366 339966 003300 333300 993300 993366 333399 333333").Split(' ');
        private readonly string[] theme = "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080".Split(' ');
        private readonly (string Bg, string Fg)[] styles;
        public Palette(WorkbookPart book)
        {
            if (book.ThemePart is { } part)
            {
                using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
                var scheme = XDocument.Load(stream).Descendants().FirstOrDefault(x => x.Name.LocalName == "clrScheme");
                var names = "lt1 dk1 lt2 dk2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink".Split(' ');
                if (scheme != null) foreach (var item in scheme.Elements())
                {
                    var c = item.Elements().FirstOrDefault();
                    int ix = Array.IndexOf(names, item.Name.LocalName);
                    string? rgb = (string?)c?.Attribute("lastClr") ?? (string?)c?.Attribute("val");
                    if (ix >= 0 && rgb?.Length == 6) theme[ix] = rgb;
                }
            }
            var sheet = book.WorkbookStylesPart?.Stylesheet;
            var fills = sheet?.Fills?.Elements<Fill>().Select(f => Resolve(f.PatternFill?.ForegroundColor, "FFFFFF")).ToArray() ?? [];
            var fonts = sheet?.Fonts?.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().Select(f => Resolve(f.Color, "000000")).ToArray() ?? [];
            styles = sheet?.CellFormats?.Elements<CellFormat>().Select(f => (
                fills.ElementAtOrDefault((int)(f.FillId?.Value ?? 0)) ?? "FFFFFF",
                fonts.ElementAtOrDefault((int)(f.FontId?.Value ?? 0)) ?? "000000")).ToArray() ?? [];
        }
        private string Resolve(ColorType? color, string fallback)
        {
            string? raw = color?.Rgb?.Value;
            if (color?.Indexed?.Value is uint i && i < Indexed.Length) raw = Indexed[i];
            if (color?.Theme?.Value is uint k && k < theme.Length) raw = theme[k];
            if (raw == null || raw.Length < 6) return fallback;
            string rgb = raw[^6..].ToUpperInvariant();
            double t = color?.Tint?.Value ?? 0;
            if (t == 0) return rgb;
            // Preserve hue and saturation when Excel changes HLS luminance.
            var ch = Enumerable.Range(0, 3).Select(j => Convert.ToInt32(rgb.Substring(j * 2, 2), 16) / 255d).ToArray();
            double l = (ch.Max() + ch.Min()) / 2, after = t < 0 ? l * (1 + t) : l + t * (1 - l);
            double scale = l is 0 or 1 ? 0 : Math.Min(after, 1 - after) / Math.Min(l, 1 - l);
            return string.Concat(ch.Select(v => Math.Clamp((int)Math.Round(255 * (after + (v - l) * scale)), 0, 255).ToString("X2")));
        }
        public Entry Read(Cell c, string[] shared)
        {
            string v = c.CellValue?.Text ?? c.InlineString?.InnerText ?? "";
            if (c.DataType?.Value == CellValues.SharedString)
                v = int.TryParse(v, out var idx) && idx >= 0 && idx < shared.Length ? shared[idx] : throw new InvalidDataException("共享字符串索引有误。请用 Excel 另存为 .xlsx 后重试。");
            if (c.DataType?.Value == CellValues.Error || (c.CellFormula != null && c.CellValue == null))
                throw new InvalidDataException($"{c.CellReference} 存在错误或公式缺少缓存值。请先在 Excel 中重算后保存。");
            uint style = c.StyleIndex?.Value ?? 0;
            var (fill, ink) = style < styles.Length ? styles[style] : ("FFFFFF", "000000");
            return new(v.Trim(), fill, ink);
        }
    }
    private static DateTime? Date(string s, bool mac)
    {
        if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double n) && n is > 2000 and < 2900000)
            return DateTime.FromOADate(n + (mac ? 1462 : 0)).Date;
        if (DateTime.TryParseExact(s, ["yyyy-M-d", "yyyy/M/d", "yyyy年M月d日", "yyyy-MM-ddTHH:mm:ss"], CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date)) return date.Date;
        return null;
    }
    private static bool History(string name) => Regex.IsMatch(name, @"^(?:历史|已)?离职(?:人员|名单|人员名单)?\s*[：:]?$");
    private static Entry[] GetRow(Row row, int width, Palette palette, string[] strings)
    {
        var result = Enumerable.Repeat(new Entry(), width + 1).ToArray();
        int col = 0;
        foreach (var c in row.Elements<Cell>())
        {
            col = c.CellReference?.Value is string a ? Number(a) : col + 1;
            if (col > width) continue;
            result[col] = palette.Read(c, strings);
        }
        return result;
    }
    private sealed record Grid(string Sheet, DateTime Month, Entry[] Header, Dictionary<int, Entry[]> Rows, Dictionary<int, int> Spans);
    private static Grid Load(string file, int start, CancellationToken ct, DateTime? month = null)
    {
        using var input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var doc = SpreadsheetDocument.Open(input, false, new OpenSettings { MaxCharactersInPart = 64_000_000 });
        var book = doc.WorkbookPart ?? throw new InvalidDataException("未找到工作簿。");
        bool mac = book.Workbook?.WorkbookProperties?.Date1904?.Value ?? false;
        var strings = book.SharedStringTablePart?.SharedStringTable?.Elements<SharedStringItem>().Select(s => s.InnerText).ToArray() ?? [];
        var palette = new Palette(book);
        foreach (var sheet in book.Workbook?.Sheets?.Elements<Sheet>() ?? [])
        {
            if (book.GetPartById(sheet.Id!.Value!) is not WorksheetPart part) continue;
            // Keep a single row in the SDK DOM. Excel writes the merge list after sheetData.
            using var reader = DocumentFormat.OpenXml.OpenXmlReader.Create(part);
            var spans = new Dictionary<int,int>(); var mapped = new Dictionary<int,Entry[]>();
            int rowNumber=0,n=0; bool ended=false; Entry[]? header=null; DateTime monthStart=default;
            while(reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if(!reader.IsStartElement) continue;
                if(reader.ElementType==typeof(MergeCell))
                {
                    var m=(MergeCell)reader.LoadCurrentElement()!;
                    var match=Regex.Match(m.Reference?.Value??"", @"^A(\d+):A(\d+)$");
                    if(match.Success) spans[int.Parse(match.Groups[1].Value)] = Math.Min(1048576,int.Parse(match.Groups[2].Value));
                    continue;
                }
                if(reader.ElementType!=typeof(Row) || ended) continue;
                rowNumber++;
                if(header==null && rowNumber>10) break;
                var row=(Row)reader.LoadCurrentElement()!;
                if(header==null)
                {
                    var h=GetRow(row,start+30,palette,strings);
                    if(Date(h[start].Text,mac) is not DateTime date || date.Day!=1 || month!=null && date!=month) continue;
                    n=DateTime.DaysInMonth(date.Year,date.Month);
                    if(Enumerable.Range(0,n).Any(j=>Date(h[start+j].Text,mac)!=date.AddDays(j))) continue;
                    header=h; monthStart=date; continue;
                }
                int ix=(int)(row.RowIndex?.Value??(uint)rowNumber);
                var values=GetRow(row,start==2?n+1:2,palette,strings);
                if(History(values[1].Text)) { ended=true; continue; }
                if(values.Any(c=>c.Text.Length!=0)) mapped[ix]=values;
            }
            if(header!=null) return new(sheet.Name!.Value!,monthStart,header,mapped,spans);
        }
        throw new InvalidDataException(start == 2 ? "找不到整月日期。请用 A 列姓名、B 列起按天连续排列的 GP 表，日期需包含年份。" : "参考表与 GP 月份不一致或格式错误，日期应从 C 列开始。");
    }
    public static Schedule Read(string file, string? reference = null, CancellationToken ct=default)
    {
        var grid = Load(file, 2, ct);
        int n = DateTime.DaysInMonth(grid.Month.Year, grid.Month.Month);
        bool[] rest = new bool[n + 1];
        bool Weekend(int d) => grid.Month.AddDays(d - 1).DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
        var dates = Enumerable.Range(1, n).ToArray();
        string common = dates.Where(d => !Weekend(d)).GroupBy(d => grid.Header[d + 1].Fill).MaxBy(g => g.Count())!.Key;
        var shaded = dates.Where(d => grid.Header[d + 1].Fill != common).ToArray();
        bool marked = shaded.Count(Weekend) >= dates.Count(Weekend) / 2;
        foreach (int d in dates) rest[d] = marked ? shaded.Contains(d) : Weekend(d);
        var notes = new List<Issue>();
        if (!marked) notes.Add(Issue.Note("calendar",0,"未能从表头识别休息日底色，暂按周六、周日计算。请核对调休。"));
        var people = new List<Employee>();
        int skipThrough = 0;
        foreach (var (row, cells) in grid.Rows)
        {
            if (row <= skipThrough) continue;
            var name = cells[1];
            if (name.Text.Length == 0) { notes.Add(new("noName",row,0,0,"缺少姓名，已跳过。","核对 GP 姓名列。")); continue; }
            int end = grid.Spans.GetValueOrDefault(row, row);
            skipThrough = end;
            var lanes = new List<Lane>();
            for (int sourceRow = row; sourceRow <= end; sourceRow++)
            {
                if (!grid.Rows.TryGetValue(sourceRow, out var sourceCells)) continue;
                Entry[] days = sourceCells[1..]; days[0] = new();
                if (sourceRow == row || days.Any(c => c.Text != "")) lanes.Add(new(sourceRow, days));
                foreach (int day in dates.Where(d => days[d].Type == Kind.Note && !days[d].Text.StartsWith("薪资")))
                    notes.Add(Issue.Note("note",sourceRow,"按备注处理，不计产出。",day,days[day].Text));
            }
            var p = new Employee(row, name.Text, lanes);
            Rules.Infer(p, name, notes);
            people.Add(p);
        }
        if (people.Count == 0) throw new InvalidDataException("GP 没有有效人员行。");
        if (!string.IsNullOrEmpty(reference))
        {
            var sample = Load(reference, 3, ct, grid.Month);
            var counts=people.CountBy(p=>p.Name).ToDictionary();
            var known = sample.Rows.Values.Where(v => v[2].Text != "").ToLookup(v => v[1].Text);
            foreach (var p in people.Where(p => !p.HasProject && p.Fallback.Text == ""))
            {
                var matches = known[p.Name].ToArray();
                if (matches.Length != 1 || counts[p.Name] != 1) continue;
                p.Fallback = matches[0][2];
                if (matches[0][1].Fill == Rules.Green && !p.Lanes.Any(l => l.Days.Any(c => c.Text != ""))) p.Start = null;
                notes.Add(Issue.Note("sample",p.Row,$"无项目，参考同月样表的「{p.Fallback.Text}」，未复制工时或合计。"));
            }
        }
        return new(grid.Month, grid.Sheet, rest, people, notes);
    }
}
