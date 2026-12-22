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
            ApplicationConfiguration.Initialize();
            if (args.Length == 0 || (args.Length == 1 && args[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)))
            {
                Application.Run(new MainWindow(args.FirstOrDefault()));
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
            bool zeroAtSix = args.LastOrDefault() == "--zero-at-18";
            if (zeroAtSix) args = args[..^1];
            if (args.Length is 3 or 4 && args[0] == "--convert")
            {
                var input = ExcelInput.Read(args[1], args.ElementAtOrDefault(3));
                input.ZeroAtSix = zeroAtSix;
                var result = Rules.Calculate(input);
                ExcelOutput.Save(result, args[2]);
                Console.WriteLine(result.Caption);
                foreach (var warning in result.Warnings) Console.WriteLine(warning);
                return 0;
            }
            Console.Error.WriteLine("GPOutput --convert GP.xlsx result.xlsx [sample.xlsx] [--zero-at-18]  |  --self-test [report.txt]");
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
