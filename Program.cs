namespace GpOutput;

internal static class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        string? report = args.Length >= 2 && args[0] == "--self-test" ? args[1] : null;
        if (report != null && (!report.EndsWith(".txt", StringComparison.OrdinalIgnoreCase) || File.Exists(report)))
        {
            Console.Error.WriteLine("自测报告应指定一个尚不存在的 .txt 文件。");
            return 2;
        }
        try
        {
#if WINDOWS
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
            ApplicationConfiguration.Initialize();
            if(args.Length==2&&args[0]=="--screenshots")
            {
                MainWindow.Screenshots(args[1]);return 0;
            }
            if (args.All(x=>x.EndsWith(".xlsx",StringComparison.OrdinalIgnoreCase)))
            {
                Application.Run(new MainWindow(args));
                return 0;
            }
#endif
            if (args.Length is 1 or 2 && args[0] == "--self-test")
            {
                string result = SelfTest.Run();
                if (report != null) File.WriteAllText(report, result);
                Console.WriteLine(result);
                return 0;
            }
            if (args.Length == 2 && args[0] == "--benchmark" && args[1].EndsWith(".txt") && !File.Exists(args[1]))
            {
                var metrics=Demo.Measure();File.WriteAllText(args[1],metrics);Console.WriteLine(metrics);return 0;
            }
            if (args.Length == 2 && args[0] == "--demo")
            {
                Reports.Save(new Analysis(Demo.Data()).View(new()),args[1]);return 0;
            }
            bool zeroAtSix = args.LastOrDefault() == "--zero-at-18";
            if (zeroAtSix) args = args[..^1];
            bool fullMonth = args.FirstOrDefault()=="--report" && args.LastOrDefault()=="--full-month";
            if (fullMonth) args = args[..^1];
            if (args.Length is 3 or 4 && args[0] is "--convert" or "--report")
            {
                var input = ExcelInput.Read(args[1], args.ElementAtOrDefault(3));
                input.ZeroAtSix = zeroAtSix; input.Options=Preferences.Load(Preferences.FileName);
                var result = Rules.Calculate(input);
                if(args[0]=="--report")
                {
                    var view=new Analysis([new Period(result,args[1],args.ElementAtOrDefault(3))]).View(new(Full:fullMonth));
                    Reports.Save(view,args[2]);Console.WriteLine(view.Scope+"  "+view.Caption);return 0;
                }
                ExcelOutput.Save(result, args[2]);
                Console.WriteLine(result.Caption);
                foreach (var warning in result.Warnings) Console.WriteLine(warning);
                return 0;
            }
            Console.Error.WriteLine("GPOutput --convert GP.xlsx result.xlsx [sample.xlsx] [--zero-at-18] | --report GP.xlsx output.html|output.xlsx [sample.xlsx] [--full-month] [--zero-at-18] | --demo output.html|output.xlsx | --benchmark metrics.txt | --self-test [report.txt]");
            return 2;
        }
        catch (Exception ex)
        {
            if (report != null) { try { File.WriteAllText(report, ex.ToString()); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { } }
            Console.Error.WriteLine(ex.ToString());
            return 1;
        }
    }
}
