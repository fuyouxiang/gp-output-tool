using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using System.Globalization;
using Font = DocumentFormat.OpenXml.Spreadsheet.Font;
using Color = DocumentFormat.OpenXml.Spreadsheet.Color;

namespace GpOutput;

internal static class ExcelOutput
{
    internal sealed class Styles
    {
        private readonly Fonts fonts = new();
        private readonly Fills fills = new();
        private readonly CellFormats formats = new();
        private readonly Dictionary<string, uint> bgIds = new();
        private readonly Dictionary<(string, bool), uint> fontIds = new();
        private readonly Dictionary<(string, string, bool, bool), uint> styleIds = new();
        public Styles()
        {
            fills.Append(new Fill(new PatternFill { PatternType = PatternValues.None }), new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            bgIds[Rules.White] = 0;
            Get();
        }
        public uint Get(string fill = Rules.White, string ink = "000000", bool bold = false, bool date = false)
        {
            var key = (fill, ink, bold, date);
            if (styleIds.TryGetValue(key, out uint id)) return id;
            if (!bgIds.TryGetValue(fill, out uint fi))
            {
                bgIds[fill] = fi = (uint)fills.ChildElements.Count;
                fills.Append(new Fill(new PatternFill(new ForegroundColor { Rgb = "FF" + fill }, new BackgroundColor { Indexed = 64U }) { PatternType = PatternValues.Solid }));
            }
            if (!fontIds.TryGetValue((ink, bold), out uint fo))
            {
                fontIds[(ink, bold)] = fo = (uint)fonts.ChildElements.Count;
                var font = new Font();
                if (bold) font.Append(new Bold());
                font.Append(new FontSize { Val = 10D }, new Color { Rgb = "FF" + ink }, new FontName { Val = "Microsoft YaHei" });
                fonts.Append(font);
            }
            styleIds[key] = id = (uint)formats.ChildElements.Count;
            formats.Append(new CellFormat(new Alignment { Horizontal = HorizontalAlignmentValues.Center, Vertical = VerticalAlignmentValues.Center })
            {
                NumberFormatId = date ? 164U : 0U,
                ApplyNumberFormat = date,
                FontId = fo,
                FillId = fi,
                BorderId = 1U,
                FormatId = 0U,
                ApplyBorder = true,
                ApplyFont = true,
                ApplyFill = true,
                ApplyAlignment = true
            });
            return id;
        }
        public Stylesheet Finish()
        {
            fonts.Count = (uint)fonts.ChildElements.Count; fills.Count = (uint)fills.ChildElements.Count; formats.Count = (uint)formats.ChildElements.Count;
            var lines = new Border();
            foreach (BorderPropertiesType edge in new BorderPropertiesType[] { new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder() })
            {
                edge.Style = BorderStyleValues.Thin; edge.Color = new Color { Rgb = "FFD6DEE5" }; lines.Append(edge);
            }
            return new Stylesheet(new NumberingFormats(new NumberingFormat { NumberFormatId = 164U, FormatCode = "m/d" }) { Count = 1 },
                fonts, fills, new Borders(new Border(), lines) { Count = 2 },
                new CellStyleFormats(new CellFormat { NumberFormatId = 0, FontId = 0, FillId = 0, BorderId = 0 }) { Count = 1 }, formats,
                new CellStyles(new CellStyle { Name = "Normal", FormatId = 0, BuiltinId = 0 }) { Count = 1 });
        }
    }
    public static string Col(int col) => col > 26 ? Col((col - 1) / 26) + (char)(65 + (col - 1) % 26) : ((char)(64 + col)).ToString();
    internal static Cell Text(int row, int col, string text, uint style = 0) => new()
    {
        CellReference = $"{Col(col)}{row}",
        StyleIndex = style,
        DataType = CellValues.InlineString,
        InlineString = new InlineString(new Text(text))
    };
    internal static Cell Number(int row, int col, decimal? number, uint style = 0)
    {
        var c = new Cell { CellReference = $"{Col(col)}{row}", StyleIndex = style };
        if (number != null) c.CellValue = new CellValue(number.Value.ToString(CultureInfo.InvariantCulture));
        return c;
    }
    internal static void WriteBook(string path, string title, Styles styles, Worksheet sheet)
    {
        using var doc = SpreadsheetDocument.Create(path, SpreadsheetDocumentType.Workbook);
        var book = doc.AddWorkbookPart();
        var part = book.AddNewPart<WorksheetPart>(); part.Worksheet = sheet;
        book.AddNewPart<WorkbookStylesPart>().Stylesheet = styles.Finish();
        book.Workbook = new Workbook(new Sheets(new Sheet { Name = title, SheetId = 1, Id = book.GetIdOfPart(part) }),
            new CalculationProperties { CalculationId = 191029, CalculationMode = CalculateModeValues.Auto, FullCalculationOnLoad = true });
    }
    private static double Width(string s) => s.Sum(c => c > 255 ? 2.2 : 1.25) + 4;
    public static void Save(Result result, string path, bool replace = false, CancellationToken ct=default)
    {
        if (!path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("输出文件名须以 .xlsx 结尾。");
        int n = result.Input.Length, total = n + 3, attendance = n + 4;
        var days = result.Input.Dates;
        var data = new SheetData(); var styles = new Styles(); var merges = new MergeCells();
        var header = new Row { RowIndex = 1, Height = 27, CustomHeight = true }; data.Append(header);
        uint title = styles.Get("E7EFF8", "19354D", true);
        header.Append(Text(1, 1, "名字", title), Text(1, 2, "项目", title));
        foreach (int d in days)
        {
            bool rest = result.Input.Rest[d];
            uint dateStyle = styles.Get(rest ? "FFE9E8" : "E7EFF8", rest ? "B12626" : "19354D", true, true);
            header.Append(Number(1, d + 2, (decimal)result.Input.Month.AddDays(d - 1).ToOADate(), dateStyle));
        }
        uint sumTitle = styles.Get("185D5B", "FFFFFF", true);
        header.Append(Text(1, total, "内部产出", sumTitle), Text(1, attendance, "应出勤", sumTitle));
        var repeats = result.Lines.GroupBy(l => l.Name).Where(g => g.Count() > 1).Select(g => g.Key).ToHashSet();
        int row = 2;
        foreach (var group in result.Groups)
        {
            ct.ThrowIfCancellationRequested();
            int first = row;
            foreach (var line in group.Items)
            {
                var r = new Row { RowIndex = (uint)row, Height = 20, CustomHeight = true }; data.Append(r);
                bool repeat = repeats.Contains(line.Name);
                string font = !repeat ? "000000" : line.NameFill == Rules.Red ? "630000" : Rules.Duplicate;
                r.Append(Text(row, 1, line.Name, styles.Get(line.NameFill, font, repeat)),
                    Text(row, 2, line.Project.Text, styles.Get(line.Project.Fill, line.Project.Ink)));
                foreach (int d in days) r.Append(Number(row, d + 2, line.Days[d].Amount, styles.Get(line.Days[d].Fill)));
                var sum = Number(row, total, line.Total, styles.Get("EFF6FB", "163853", true));
                sum.CellFormula = new CellFormula($"SUM(C{row}:{Col(n + 2)}{row})"); r.Append(sum);
                r.Append(Number(row, attendance, row == first ? group.Attendance : null,
                    styles.Get(group.Attendance == null ? "FFE8B9" : "E5F4F0", "134F49", true)));
                row++;
            }
            if (row - first > 1) merges.Append(new MergeCell { Reference = $"{Col(attendance)}{first}:{Col(attendance)}{row - 1}" });
        }
        static Column Band(int start, int end, double width) => new() { Min = (uint)start, Max = (uint)end, Width = width, CustomWidth = true };
        var columns = new Columns(Band(1, 1, Math.Max(14, result.Lines.Max(l => Width(l.Name)))),
            Band(2, 2, Math.Max(24, result.Lines.Max(l => Width(l.Project.Text)))), Band(3, n + 2, 8), Band(total, attendance, 14));
        var view = new SheetView(new Pane { HorizontalSplit = 2, VerticalSplit = 1, TopLeftCell = "C2", ActivePane = PaneValues.BottomRight, State = PaneStateValues.Frozen },
            new Selection { Pane = PaneValues.BottomRight, ActiveCell = "C2", SequenceOfReferences = new ListValue<StringValue> { InnerText = "C2" } })
        { WorkbookViewId = 0, ShowGridLines = false };
        var sheet = new Worksheet(new SheetDimension { Reference = $"A1:{Col(attendance)}{row - 1}" }, new SheetViews(view), columns, data);
        if (merges.HasChildren) { merges.Count = (uint)merges.ChildElements.Count; sheet.Append(merges); }
        var temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path))!, $".{Guid.NewGuid():N}.tmp");
        try
        {
            WriteBook(temp, $"{result.Input.Month.Month}月", styles, sheet);
            using (var check = SpreadsheetDocument.Open(temp, false))
            {
                var problem = new OpenXmlValidator().Validate(check).FirstOrDefault();
                if (problem != null) throw new InvalidDataException($"Excel 文件校验失败。{problem.Path?.XPath} {problem.Description}");
            }
            ct.ThrowIfCancellationRequested();
            File.Move(temp, path, replace);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}
