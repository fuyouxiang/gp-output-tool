using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Encodings.Web;
using System.Text.Unicode;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using static GpOutput.ExcelOutput;

namespace GpOutput;
internal static class Reports
{
    public static void Save(Report report,string path,bool replace=false,CancellationToken ct=default)
    {
        string ext=Path.GetExtension(path).ToLowerInvariant();
        if(ext is not (".xlsx" or ".html"))throw new InvalidDataException("分析报告请保存为 .html 或 .xlsx。");
        if(report.Months.Any(p=>new[]{p.Path,p.Sample}.Any(f=>!string.IsNullOrEmpty(f)&&Path.GetFullPath(f).Equals(Path.GetFullPath(path),StringComparison.OrdinalIgnoreCase))))throw new IOException("不能覆盖输入文件。");
        SafeOutput.Write(path,replace,file=>{
            var tables=report.Tables();ct.ThrowIfCancellationRequested();
            if(ext==".xlsx")Book(report,tables,file,ct);else Html(report,tables,file,ct);
        },ct);
    }
    private static void Html(Report r,TableData[] tables,string path,CancellationToken ct)
    {
        using var reader=new StreamReader(typeof(Reports).Assembly.GetManifestResourceStream("Dashboard.tpl")!);
        var text=reader.ReadToEnd().Split("@@DATA@@");
        var payload=new {r.Scope,r.Method,r.Total,r.Attendance,r.Pending,r.Extra,r.Leave,r.Alerts,r.Working,Generated=r.Generated.ToString("yyyy-MM-dd HH:mm"),Tables=tables};
        using var file=File.Create(path);
        file.Write(Encoding.UTF8.GetBytes(text[0]));
        // The encoder escapes HTML-sensitive input (including </script>) in the JSON data block.
        JsonSerializer.SerializeAsync(file,payload,new JsonSerializerOptions{Encoder=JavaScriptEncoder.Create(UnicodeRanges.All)},ct).GetAwaiter().GetResult();
        file.Write(Encoding.UTF8.GetBytes(text[1]));
    }
    private static void Book(Report r,TableData[] tables,string path,CancellationToken ct)
    {
        using(var doc=SpreadsheetDocument.Create(path,SpreadsheetDocumentType.Workbook))
        {
            var book=doc.AddWorkbookPart();var sheets=new Sheets();book.Workbook=new Workbook(sheets);
            WorksheetPart Add(string name)
            {
                var part=book.AddNewPart<WorksheetPart>();sheets.Append(new Sheet{Name=name,SheetId=(uint)sheets.ChildElements.Count+1,Id=book.GetIdOfPart(part)});return part;
            }
            var styles=new Styles();var navy=styles.Get("163353","FFFFFF",true);var teal=styles.Get("08786F","FFFFFF",true);
            uint light=styles.Get("E4F6F1","085C55",true),alt=styles.Get("F1F6FC","233B53"),baseStyle=styles.Get("FFFFFF","233B53");
            var home=Add("大屏总览");var data=new SheetData();var merges=new MergeCells();
            void Banner(int row,string value,uint style)
            {
                data.Append(new Row(Text(row,1,value,style)){RowIndex=(uint)row,Height=25,CustomHeight=true});merges.Append(new MergeCell{Reference=$"A{row}:L{row}"});
            }
            Banner(1,$"GP   /   产出分析大盘     ·     {r.Generated:yyyy-MM-dd HH:mm}",navy);Banner(2,r.Scope,alt);
            var headers=new Row{RowIndex=3,Height=24,CustomHeight=true};var values=new Row{RowIndex=4,Height=30,CustomHeight=true};data.Append(headers,values);
            int col=1;foreach(var (title,value) in new (string,decimal)[]{("内部产出",r.Total),("应出勤",r.Attendance),("人数",r.People.Length),("加班",r.Extra),("请假",r.Leave),("需核对",r.Alerts)})
            {
                headers.Append(Text(3,col,title,teal));values.Append(Number(4,col,value,light));
                foreach(int j in new[]{3,4}) merges.Append(new MergeCell{Reference=$"{Col(col)}{j}:{Col(col+1)}{j}"});col+=2;
            }
            Banner(5,$"待定 {r.Pending} 人月   ·   {r.Working} 个工作日   ·   底部工作表可筛选，各月截止日见「统计口径」",alt);
            Banner(40,r.Method[..r.Method.IndexOf('。',10)],alt);Banner(41,r.Method[(r.Method.IndexOf('。',10)+1)..],alt);
            home.Worksheet=new Worksheet(new SheetViews(new SheetView{WorkbookViewId=0,ShowGridLines=false,ZoomScale=85}),new Columns(new Column{Min=1,Max=12,Width=14,CustomWidth=true}),data,merges);
            foreach(var t in tables)
            {
                ct.ThrowIfCancellationRequested();var part=Add(t.Name);
                using var writer=OpenXmlWriter.Create(part);
                writer.WriteStartElement(new Worksheet());
                writer.WriteElement(new SheetViews(new SheetView(new Pane{VerticalSplit=1,HorizontalSplit=1,State=PaneStateValues.Frozen,TopLeftCell="B2",ActivePane=PaneValues.BottomRight}){WorkbookViewId=0,ShowGridLines=false}));
                var cols=new Columns();
                for(int k=0;k<t.Titles.Length;k++)
                {
                    double width=t.Titles[k] switch {"影响" or "建议"=>64,"项目" or "末月环比" or "环比" or "跨月关联" or "非项目关键词" or "涉及项目" or "原始内容" or "GP 位置"=>30,_=>t.Name=="逐日产出"&&k>4?7:16};
                    cols.Append(new Column{Min=(uint)k+1,Max=(uint)k+1,Width=width,CustomWidth=true});
                }
                writer.WriteElement(cols);writer.WriteStartElement(new SheetData());
                for(int i=0;i<=t.Rows.Length;i++)
                {
                    ct.ThrowIfCancellationRequested();writer.WriteStartElement(new Row{RowIndex=(uint)i+1,Height=i==0?26:20,CustomHeight=true});
                    var row=i==0?t.Titles:t.Rows[i-1];
                    for(int k=0;k<row.Length;k++)
                    {
                        uint style=i==0?navy:i%2==0?alt:baseStyle;
                        if(i>0 && t.Name=="逐日产出" && k>4)
                        {
                            var p=r.Parts[i-1];int d=k-4;
                            if(d>=p.A&&d<=p.B)style=styles.Get(p.Line.Days[d].Fill);
                        }
                        var v=row[k];
                        if(v is string s) writer.WriteElement(Text(i+1,k+1,s,style));
                        else writer.WriteElement(Number(i+1,k+1,v==null?null:Convert.ToDecimal(v,CultureInfo.InvariantCulture),style));
                    }
                    writer.WriteEndElement();
                }
                writer.WriteEndElement();writer.WriteElement(new AutoFilter{Reference=$"A1:{Col(t.Titles.Length)}{t.Rows.Length+1}"});writer.WriteEndElement();
            }
            Charts(home,tables);book.AddNewPart<WorkbookStylesPart>().Stylesheet=styles.Finish();
        }
        using var check=SpreadsheetDocument.Open(path,false);
        if(check.WorkbookPart!.WorksheetParts.Count()!=tables.Length+1)throw new InvalidDataException("报告工作表数量不符。");
        foreach(var part in check.WorkbookPart.WorksheetParts.Where(p=>p.DrawingsPart!=null))
        {
            var validator=new OpenXmlValidator();
            var problem=validator.Validate(part).Concat(validator.Validate(part.DrawingsPart!)).Concat(part.DrawingsPart!.ChartParts.SelectMany(p=>validator.Validate(p))).FirstOrDefault();
            if(problem!=null)throw new InvalidDataException($"图表检查失败 {problem.Path?.XPath} {problem.Description}");
        }
    }
    private static void Charts(WorksheetPart part,TableData[] tables)
    {
        var drawing=part.AddNewPart<DrawingsPart>();var xml=new StringBuilder();int idx=0;
        void Plot(int table,int col,int row,string title,int valueColumn,bool line=false)
        {
            var t=tables[table];int n=Math.Min(t.Rows.Length,line?366:10);if(n==0)return;
            var entries=t.Rows.Take(n).ToArray();string column=Col(valueColumn+1);
            string points(int k)=>string.Concat(entries.Select((x,i)=>$"<c:pt idx=\"{i}\"><c:v>{System.Security.SecurityElement.Escape(Convert.ToString(x[k],CultureInfo.InvariantCulture))}</c:v></c:pt>"));
            string chart=line?"lineChart":"barChart", direction=line?"":"<c:barDir val=\"col\"/>",color=table switch{0=>"187E79",1=>"4267BD",2=>"17867C",_=>"CB7632"};
            var cp=drawing.AddNewPart<ChartPart>();idx++;
            string paint=line?$"<a:ln w=\"28000\"><a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill></a:ln>":$"<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>";
            Put(cp,$"""
            <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>
            <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1300" b="1"/><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx></c:title>
            <c:plotArea><c:layout/><c:{chart}>{direction}<c:grouping val="{(line?"standard":"clustered")}"/>
            <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>{title}</c:v></c:tx><c:spPr>{paint}</c:spPr>
            <c:cat><c:strRef><c:f>'{t.Name}'!$A$2:$A${n+1}</c:f><c:strCache><c:ptCount val="{n}"/>{points(0)}</c:strCache></c:strRef></c:cat>
            <c:val><c:numRef><c:f>'{t.Name}'!${column}$2:${column}${n+1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>{points(valueColumn)}</c:numCache></c:numRef></c:val>
            </c:ser><c:axId val="1"/><c:axId val="2"/></c:{chart}>
            <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
            <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>
            </c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>
            """);
            string Mark(string name,int x,int y)=>$"<xdr:{name}><xdr:col>{x}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{y}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{name}>";
            xml.Append($"""
            <xdr:twoCellAnchor>{Mark("from",col,row)}{Mark("to",col+6,row+16)}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{idx}" name="{title}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{drawing.GetIdOfPart(cp)}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>
            """);
        }
        Plot(2,0,6,"每日内部产出",1,true);Plot(0,6,6,"项目投入 · 前十",2);Plot(3,0,23,"逐月加班人天",3);Plot(1,6,23,"人员产出 · 前十",2);
        Put(drawing,$"""<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{xml}</xdr:wsDr>""");
        part.Worksheet!.Append(new Drawing{Id=part.GetIdOfPart(drawing)});
    }
    static void Put(OpenXmlPart part,string xml){using var stream=part.GetStream(FileMode.Create,FileAccess.Write);stream.Write(Encoding.UTF8.GetBytes(xml));}
}
