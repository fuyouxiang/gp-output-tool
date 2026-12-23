#if WINDOWS
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
namespace GpOutput;
internal sealed partial class MainWindow
{
    string? captureDir;
    public static void SmokeTest(string file,string sampleFile,int count)
    {
        using var ui=new MainWindow(test:true);
        ui.Show();Application.DoEvents();
        var period=new Period(Rules.Calculate(ExcelInput.Read(file,sampleFile)),file,sampleFile);
        ui.Adopt(new Analysis([period]));
        for(int i=0;i<Pages.Length;i++){ui.Page(i);ui.Refresh();Application.DoEvents();}
        ui.Page(2);
        if(ui.grid.RowCount!=count||!ui.save.Enabled||!ui.html.Enabled||!ui.excel.Enabled)throw new InvalidDataException("GUI preview and export actions");
        ui.search.Text="示例甲";ui.Render();ui.SortColumn(4);
        if(ui.grid.RowCount!=1||ui.report?.Total!=19)throw new InvalidDataException("GUI filter");
        ui.ResetFilters();ui.Page(5);
        if(ui.grid.RowCount==0)throw new InvalidDataException("GUI issues");
        ui.Navigate(3,"高原");if(ui.grid.RowCount!=1)throw new InvalidDataException("GUI project drilldown");
        ui.ResetFilters();ui.ScreenMode(true);ui.ScreenMode(false);ui.Close();
    }
    [DllImport("gdi32.dll",CharSet=CharSet.Unicode,ExactSpelling=true)]
    static extern int AddFontResourceExW(string file,uint flags,IntPtr ignored);
    void SavePicture(Form form,string key)
    {
        Application.DoEvents();form.Refresh();Application.DoEvents();
        // The headless runner's screen coordinates can differ from the non-client
        // frame. Capture a borderless form directly, without copying screen pixels.
        using var bmp=new Bitmap(form.Width,form.Height,PixelFormat.Format24bppRgb);
        form.DrawToBitmap(bmp,new(Point.Empty,bmp.Size));
        using var output=new FileStream(Path.Combine(captureDir!,key+".png"),FileMode.CreateNew);
        bmp.Save(output,ImageFormat.Png);
    }
    // Automated documentation uses only a self-contained fictional fixture, never a user's workbooks or settings.
    public static void Screenshots(string directory)
    {
        if(Directory.Exists(directory)&&Directory.EnumerateFileSystemEntries(directory).Any())throw new IOException("Use a new screenshot directory");
        Directory.CreateDirectory(directory);
        using var fonts=new PrivateFontCollection();
        if(Environment.GetEnvironmentVariable("GP_DEMO_FONT") is string file)
        {
            if(AddFontResourceExW(file,16,IntPtr.Zero)==0)throw new IOException("Demo font unavailable");
            fonts.AddFontFile(file);demoFamily=fonts.Families[0];
        }
        using var ui=new MainWindow(test:true){captureDir=directory,FormBorderStyle=FormBorderStyle.None};
        ui.Show();ui.ClientSize=new(1430,862);ui.Arrange();ui.SavePicture(ui,"start");
        var data=Demo.Data();
        if(data.Any(m=>m.Input.People.Any(p=>p.Name!=$"成员 {p.Row-1:000}")))throw new InvalidDataException("Demo names");
        ui.Adopt(new Analysis(data));ui.foot.Text="演示数据    ·    仅用于说明操作，姓名和项目均为虚构";
        void View(int page,string key,int mode=0)
        {
            ui.Page(page);if(mode!=0)ui.Mode(mode);ui.SavePicture(ui,key);
        }
        View(0,"overview");View(1,"import");ui.Calendar();ui.ThroughDialog();
        Choose(ui.month,data[^1].Label);View(2,"output");ui.EditSelected();ui.RangeDialog();
        ui.ResetFilters();View(3,"projects");View(3,"months",1);View(3,"flow",2);
        View(4,"people");ui.SortColumn(6);ui.SortColumn(6);ui.NextChart();ui.SavePicture(ui,"overtime");
        Choose(ui.person,ui.report!.People.First(p=>p.Projects.Contains('、')).Id);
        View(4,"member",1);View(4,"timeline",2);
        ui.ResetFilters();View(5,"alerts");ui.DetailDialog();Choose(ui.issueLevel,"业务预警");ui.SavePicture(ui,"business");
        ui.ResetFilters();View(6,"screen");ui.NextChart();ui.full=true;ui.Arrange();ui.SavePicture(ui,"wall");ui.full=false;
        View(7,"settings");ui.Page(0);ui.ExportPrompt(ui.report!.Scope+"\n"+ui.report.Caption,ui.report.Alerts,"HTML");
        ui.Close();
    }
}
#endif
