#if WINDOWS
using System.Drawing.Drawing2D;
namespace GpOutput;

// GDI+ only. No browser runtime or internet connection is needed for the desktop charts.
internal sealed class DashboardView : Control
{
    readonly List<(Rectangle Rect,string Tip,Action Go)> hits=[];
    readonly ToolTip tips=new();
    public Report? Data;
    public int Page, Slide;
    public Action<int,string>? Navigate;
    public Action? Import;
    public bool Dark=>Page==6;
    static Color Hex(string hex)=>ColorTranslator.FromHtml("#"+hex);
    Color Ink=>Dark?Hex("F0F7FF"):Hex("19324D");
    Color Muted=>Dark?Hex("A4BDCF"):Hex("63788D");
    Color Paper=>Dark?Hex("10273C"):Color.White;
    Color Track=>Dark?Hex("25405A"):Hex("EBF1F6");
    Color Teal=>Dark?Hex("51D8C6"):Hex("078476");
    Color Blue=>Dark?Hex("81ABFF"):Hex("426DC2");
    Color Orange=>Dark?Hex("FFBD78"):Hex("CA692D");
    int U(float n)=>(int)Math.Round(n*DeviceDpi/96f);
    public DashboardView()
    {
        DoubleBuffered=true;ResizeRedraw=true;AccessibleName="数据图表";
        MouseMove+=(_,e)=>{
            var match=hits.LastOrDefault(h=>h.Rect.Contains(e.Location));
            Cursor=match.Go==null?Cursors.Default:Cursors.Hand;
            if(tips.GetToolTip(this)!=match.Tip)tips.SetToolTip(this,match.Tip);
        };
        MouseClick+=(_,e)=>hits.LastOrDefault(h=>h.Rect.Contains(e.Location)).Go?.Invoke();
    }
    protected override void Dispose(bool disposing){if(disposing)tips.Dispose();base.Dispose(disposing);}
    static void Box(Graphics g,Rectangle r,Color color,int radius=10)
    {
        if(r.Width<1||r.Height<1)return;
        using var brush=new SolidBrush(color);
        int d=Math.Min(radius*2,Math.Min(r.Width,r.Height));if(d<=2){g.FillRectangle(brush,r);return;}
        using var path=new GraphicsPath();path.AddArc(r.X,r.Y,d,d,180,90);path.AddArc(r.Right-d,r.Y,d,d,270,90);path.AddArc(r.Right-d,r.Bottom-d,d,d,0,90);path.AddArc(r.X,r.Bottom-d,d,d,90,90);path.CloseFigure();g.FillPath(brush,path);
    }
    void Write(Graphics g,string s,Rectangle r,float size,Color color,bool bold=false,int align=0)
    {
        if(r.Width<=1||r.Height<=1)return;
        using var f=new Font(Font.FontFamily,size,bold?FontStyle.Bold:FontStyle.Regular);
        TextRenderer.DrawText(g,s,f,r,color,TextFormatFlags.VerticalCenter|TextFormatFlags.SingleLine|TextFormatFlags.EndEllipsis|TextFormatFlags.NoPrefix|(align==1?TextFormatFlags.HorizontalCenter:align==2?TextFormatFlags.Right:TextFormatFlags.Left));
    }
    float NumberSize(Graphics g,string text,int width,float preferred)
    {
        for(float size=preferred;size>8;size--)
        {
            using var font=new Font(Font.FontFamily,size,FontStyle.Bold);
            if(TextRenderer.MeasureText(g,text,font,Size.Empty,TextFormatFlags.SingleLine|TextFormatFlags.NoPrefix).Width<=width)return size;
        }
        return 8;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);var g=e.Graphics;hits.Clear();g.SmoothingMode=SmoothingMode.AntiAlias;
        g.Clear(Dark?Hex("071828"):MainWindow.Paper);
        int w=Width,h=Height,gap=U(12);if(w<U(300)||h<U(55))return;
        var r=Data;
        if(r==null || r.Months.Length==0 && Page==1)
        {
            Box(g,new(0,0,w,h),Paper,16);
            Write(g,"从一份 GP 排班表开始",new(10,h/2-U(94),w-20,U(44)),18,Ink,true,1);
            Write(g,"拖入一个或多个 .xlsx 文件    /    A 列姓名，B 列起为连续整月日期",new(10,h/2-U(41),w-20,U(30)),10,Muted,false,1);
            Rectangle button=new(w/2-U(85),h/2+U(15),U(170),U(45));Box(g,button,Teal);Write(g,"选择 GP 表",button,11,Color.White,true,1);
            hits.Add((button,"选择一个或多个 GP 文件",()=>Import?.Invoke()));
            Write(g,"离线处理   ·   原表保持不变   ·   关闭窗口后清空本次数据",new(5,h/2+U(77),w-10,U(32)),9,Muted,false,1);return;
        }
        int top=0;
        if(Dark)
        {
            Write(g,"GP    /    产出数据大屏",new(4,0,w/2,U(46)),17,Ink,true);
            Write(g,r.Scope+"     ·     "+DateTime.Now.ToString("HH:mm"),new(w/3,0,2*w/3-5,U(46)),10,Muted,false,2);top=U(55);
        }
        int ch=U(Dark?94:80),cw=(w-5*gap)/6;
        (string Name,string Value,int To)[] cards=[("内部产出",$"{r.Total:#,##0.#}",2),(r.Pending==0?"应出勤":$"应出勤 · 待定 {r.Pending}",r.Attendance.ToString("N0"),4),("人员数量",r.People.Length.ToString(),4),("加班人天",r.Extra.ToString(),4),("请假人天",$"{r.Leave:0.#}",4),("需核对",r.Alerts.ToString(),5)];
        // Keep all six values at the same size and fit the longest one, even in windowed presentation mode.
        float valueSize=cards.Min(c=>NumberSize(g,c.Value,cw-gap-U(5),Dark?21:18));
        for(int i=0;i<6;i++)
        {
            var card=cards[i];var rect=new Rectangle(i*(cw+gap),top,i==5?w-i*(cw+gap):cw,ch);
            Box(g,rect,i==0?Hex("097E74"):Paper);
            Write(g,card.Name,new(rect.X+gap,top+U(6),rect.Width-gap,U(25)),9,i==0?Hex("DBF8EF"):Muted);
            Write(g,card.Value,new(rect.X+gap,top+U(28),rect.Width-gap,ch-U(31)),valueSize,i==0?Color.White:i==5?Orange:Ink,true);
            hits.Add((rect,card.Name+" "+card.Value+" · 查看明细",()=>Navigate?.Invoke(card.To,"")));
        }
        top+=ch+gap;if(h-top<U(104))return;
        bool two=(Page==0||Dark)&&h-top>U(310);int height=two?(h-top-gap)/2:h-top;
        int left=(int)((w-gap)*0.57);
        Rectangle A=new(0,top,left,height),B=new(left+gap,top,w-left-gap,height),C=new(0,top+height+gap,left,height),D=new(left+gap,top+height+gap,w-left-gap,height);
        void Panel(Rectangle box,string title,string note)
        {
            Box(g,box,Paper);Write(g,title,new(box.X+gap,box.Y+U(5),box.Width*2/3,U(30)),10.5f,Ink,true);
            Write(g,note,new(box.X+box.Width/2,box.Y+U(5),box.Width/2-gap,U(30)),8.5f,Muted,false,2);
        }
        void TrendChart(Rectangle box)
        {
            bool monthly=(Slide%2==1 ^ r.Daily.Length>100)&&r.Monthly.Length>1;
            var data=monthly?r.Monthly:r.Daily;Panel(box,"内部产出趋势",monthly?"按月 · 人天":"按日 · 人天");if(data.Length==0)return;
            int a=box.X+U(54),b=box.Right-U(30),baseY=box.Bottom-U(31),ht=box.Height-U(78);
            decimal max=Math.Max(1,data.Max(d=>d.Total));using var grid=new Pen(Track);using var line=new Pen(Teal,U(2));using var dots=new SolidBrush(Teal);
            for(int i=0;i<=3;i++)
            {
                int y=baseY-ht*i/3;g.DrawLine(grid,a,y,b,y);Write(g,$"{max*i/3:0.#}",new(box.X+2,y-U(10),U(45),U(20)),8,Muted,false,2);
            }
            var points=data.Select((d,i)=>new Point(data.Length==1?(a+b)/2:a+i*(b-a)/(data.Length-1),baseY-(int)(ht*d.Total/max))).ToArray();
            if(points.Length>1){using var fill=new SolidBrush(Color.FromArgb(26,Teal));g.FillPolygon(fill,(Point[])[new(a,baseY),..points,new(b,baseY)]);g.DrawLines(line,points);}
            for(int i=0;i<points.Length;i++)
            {
                var p=points[i];var day=data[i];if(points.Length<65)g.FillEllipse(dots,p.X-3,p.Y-3,6,6);
                if(i%Math.Max(1,(int)Math.Ceiling(data.Length/(box.Width>U(560)?7d:5d)))==0)Write(g,monthly?day.Date:day.Date[5..],new(p.X-U(31),baseY+3,U(62),U(22)),8,Muted,false,1);
                hits.Add((new(p.X-6,p.Y-9,12,18),$"{day.Date}   产出 {day.Total:0.#}   加班 {day.Extra}",()=>Navigate?.Invoke(-1,day.Date)));
            }
        }
        void Bars(Rectangle box,bool members)
        {
            bool load=members&&Slide%2==1;
            var items=members?r.People.Select(p=>(Name:p.Name,Value:load?p.Extra:p.Total,Key:p.Id)).OrderByDescending(p=>p.Value).ToArray():r.Projects.Select(p=>(Name:p.Project,Value:p.Total,Key:p.Project)).ToArray();
            Panel(box,members?load?"人员加班":"人员贡献":"项目投入","点击查看明细");
            int n=Math.Min(items.Length,Math.Clamp((box.Height-U(43))/U(27),2,8));if(n==0)return;
            int row=(box.Height-U(44))/n;decimal max=Math.Max(1,items[0].Value);
            for(int i=0;i<n;i++)
            {
                var v=items[i];int y=box.Y+U(36)+i*row,x=box.X+box.Width/3,len=box.Right-U(83)-x;
                Write(g,v.Name,new(box.X+gap,y,box.Width/3-gap*2,row),9,Ink);
                Rectangle track=new(x,y+row/2-U(4),len,U(9));Box(g,track,Track);track.Width=(int)(track.Width*v.Value/max);Box(g,track,members?Blue:Teal);
                Write(g,$"{v.Value:0.#}",new(box.Right-U(82),y,U(68),row),9,Ink,true,2);
                hits.Add((new(box.X,y,box.Width,row),v.Name+$"   {v.Value:0.#}",()=>Navigate?.Invoke(members?4:3,v.Key)));
            }
        }
        void Heat(Rectangle box)
        {
            if(r.Monthly.Length==0)return;var label=r.Monthly[^(1+Slide%r.Monthly.Length)].Date;
            var days=r.Daily.Where(d=>d.Date.StartsWith(label)).ToArray();Panel(box,"产出热力日历",label);
            var first=DateTime.ParseExact(label+"-01","yyyy-MM-dd",null);int off=((int)first.DayOfWeek+6)%7;
            int cell=(box.Width-gap*2)/7,hh=(box.Height-U(42))/7;
            for(int i=0;i<7;i++)Write(g,"一二三四五六日"[i].ToString(),new(box.X+gap+i*cell,box.Y+U(33),cell,hh),8,Muted,false,1);
            decimal max=Math.Max(1,days.Max(d=>d.Total));
            foreach(var day in days)
            {
                int d=int.Parse(day.Date[^2..]),ix=d+off-1;
                Rectangle rect=new(box.X+gap+ix%7*cell,box.Y+U(34)+(ix/7+1)*hh,cell-3,hh-2);
                Box(g,rect,Color.FromArgb((int)(18+205*day.Total/max),Teal),4);
                var text=Dark?(day.Total>max*.5m?MainWindow.Night:Ink):(day.Total>max*.78m?Color.White:Ink);
                Write(g,d.ToString(),rect,8,text,false,1);
                hits.Add((rect,$"{day.Date}   产出 {day.Total:0.#}",()=>Navigate?.Invoke(-1,day.Date)));
            }
        }
        void Ring(Rectangle box)
        {
            Panel(box,"排班构成","按项目行计天");
            int[] nums=[r.Projects.Where(p=>p.Type=="内部").Sum(p=>p.Days),r.Projects.Where(p=>p.Type=="非项目").Sum(p=>p.Days),r.Projects.Where(p=>p.Type=="外派").Sum(p=>p.Days)];
            int total=nums.Sum(),size=Math.Min(box.Width/3,box.Height-U(76)),x=box.X+box.Width/4,y=box.Y+box.Height/2+U(12);float start=-90;
            string[] labels=["内部项目","非项目","外派"];Color[] colors=[Teal,Orange,Blue];
            for(int i=0;i<3;i++)
            {
                using var pen=new Pen(colors[i],Math.Max(3,size/7));float sweep=360f*nums[i]/Math.Max(total,1);
                if(sweep>0)g.DrawArc(pen,x-size/2,y-size/2,size,size,start,sweep);start+=sweep;
                Write(g,labels[i]+"    "+nums[i],new(box.X+box.Width/2,y+U((i-1)*24)-U(12),box.Width/2-gap,U(25)),9,colors[i],true);
            }
            Write(g,total.ToString(),new(x-size/2,y-U(16),size,U(32)),11,Ink,true,1);
        }
        if(Page==5)
        {
            Panel(A,"预警分布","点击分类筛选");var groups=r.Issues.GroupBy(i=>i.Level).ToArray();int x=A.X+gap,full=A.Width-2*gap;
            for(int i=0;i<groups.Length;i++)
            {
                var group=groups[i];int width=(int)(full*(double)group.Count()/r.Issues.Length);Color color=group.Key=="警告"?Orange:group.Key=="提示"?Blue:Teal;
                Box(g,new(x,A.Y+A.Height/2-U(8),width,U(16)),color,2);x+=width;
                var rect=new Rectangle(A.X+gap+i*full/3,A.Bottom-U(42),full/3,U(30));Write(g,group.Key+"  "+group.Count(),rect,9,color,true);hits.Add((rect,group.Key,()=>Navigate?.Invoke(5,group.Key)));
            }
            Heat(B);
        }
        else if(Page==3){TrendChart(A);Ring(B);}
        else if(Page==4){TrendChart(A);Heat(B);}
        else {TrendChart(A);Bars(B,false);if(two){Bars(C,true);if(Slide%2==0)Heat(D);else Ring(D);}}
    }
}
#endif
