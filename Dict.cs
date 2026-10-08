using System.Text.Json;
using System.Text.RegularExpressions;

// Справочник соответствий: «сеть + код товара (или название с ценника)» -> товар Лист2.
// Заполняется в окне проверки; при следующих запусках товар находится сразу.
static class Dict
{
    public const string Skip = "__не_записывать__";
    static readonly string FilePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr", "dictionary.json");
    static readonly object Gate = new();
    static Dictionary<string, string>? map;

    static Dictionary<string, string> Map
    {
        get
        {
            lock (Gate)
            {
                if (map == null)
                {
                    try { map = JsonSerializer.Deserialize<Dictionary<string, string>>(File.ReadAllText(FilePath)) ?? new(); }
                    catch { map = new(); }
                }
                return map;
            }
        }
    }

    public static string FileName => FilePath;
    public static int Count => Map.Count;

    static IEnumerable<string> Keys(string chain, Row r)
    {
        // штрихкод одинаков во всех сетях — общий ключ
        if (Ean.Valid(r.Ean)) yield return $"ean|{r.Ean}";
        var code = Regex.Replace(r.Code ?? "", @"\D", "");
        if (code.Length >= 4) yield return $"{chain}|код|{code}";
        var k = Matcher.Key(r.Name);
        if (k.Length >= 5) yield return $"{chain}|имя|{k}";
    }

    public static string? Find(string chain, Row r)
    {
        lock (Gate)
            foreach (var k in Keys(chain, r))
                if (Map.TryGetValue(k, out var v)) return v;
        return null;
    }

    public static void Set(string chain, Row r, string value)
    {
        lock (Gate)
            foreach (var k in Keys(chain, r)) Map[k] = value;
    }

    public static void Save()
    {
        lock (Gate)
        {
            if (map == null) return;
            Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
            File.WriteAllText(FilePath, JsonSerializer.Serialize(map, new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            }));
        }
    }
}
