using System.Text.Json;
using System.Text.Encodings.Web;

namespace GpOutput;

internal record Preferences
{
    public string[] Keywords { get; init; } = ["内培", "培训", "待岗", "培训班"];
    public int Streak { get; init; } = 6;
    public int Change { get; init; } = 30;
    public static string FileName => Path.Combine(AppContext.BaseDirectory, "settings.json");
    public string[] Matches(string project) => Keywords.Where(w => project.Contains(w, StringComparison.OrdinalIgnoreCase)).ToArray();
    public Preferences Clean()
    {
        if (Keywords == null || Streak is <0 or >365 || Change is <0 or >10000) throw new InvalidDataException("请检查关键词和预警阈值。");
        return this with { Keywords = Keywords.Where(s=>!string.IsNullOrWhiteSpace(s)).Select(s=>s.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).ToArray() };
    }
    public static Preferences Load(string path) => File.Exists(path) ? (JsonSerializer.Deserialize<Preferences>(File.ReadAllText(path)) ?? throw new InvalidDataException("配置为空")).Clean() : new();
    public void Save(string path) => SafeOutput.Write(path,true, temp=>File.WriteAllText(temp,JsonSerializer.Serialize(Clean(),new JsonSerializerOptions { WriteIndented=true, Encoder=JavaScriptEncoder.UnsafeRelaxedJsonEscaping })));
}
internal static class SafeOutput
{
    public static void Write(string dest, bool replace, Action<string> generate, CancellationToken ct=default)
    {
        string path=Path.GetFullPath(dest), temp=Path.Combine(Path.GetDirectoryName(path)!, $".{Guid.NewGuid():N}.tmp");
        try { ct.ThrowIfCancellationRequested(); generate(temp); ct.ThrowIfCancellationRequested(); File.Move(temp,path,replace); }
        finally { if(File.Exists(temp)) File.Delete(temp); }
    }
}

internal record Issue(string Code, int Row, int First, int Last, string Text, string Advice, string Raw="", string Project="", string Level="警告")
{
    public DateTime Month { get; init; }
    public string Sheet { get; init; }="";
    public string Name { get; init; }="";
    public string Id { get; init; }="";
    public string Cell => Row<=0 ? Sheet : $"{Sheet}!{ExcelOutput.Col(First+1)}{Row}"+(Last>First?$":{ExcelOutput.Col(Last+1)}{Row}":"");
    public string Message => (Row>0?$"GP 第 {Row} 行 ":"")+Text+" "+Advice;
    public static Issue Note(string code,int row,string text,int day=0,string raw="")=>new(code,row,day,day,text,"",raw,Level:"提示");
}
