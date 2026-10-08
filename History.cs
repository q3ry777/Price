using System.Text.Json;

// История записанных цен: «сеть + товар Лист2» -> последняя цена и дата.
// Нужна для проверки аномалий: цена в разы отличается от прошлой — на проверку.
static class History
{
    public sealed record Entry(decimal Price, string Date);

    static readonly string FilePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr", "history.json");
    static readonly object Gate = new();
    static Dictionary<string, Entry>? map;

    static Dictionary<string, Entry> Map
    {
        get
        {
            lock (Gate)
            {
                if (map == null)
                {
                    try { map = JsonSerializer.Deserialize<Dictionary<string, Entry>>(File.ReadAllText(FilePath)) ?? new(); }
                    catch { map = new(); }
                }
                return map;
            }
        }
    }

    static string Key(string chain, string product) => $"{chain}|{Matcher.Clean(product).ToUpperInvariant()}";

    public static Entry? Get(string chain, string product)
    {
        lock (Gate) return Map.TryGetValue(Key(chain, product), out var e) ? e : null;
    }

    public static void Set(string chain, string product, decimal price)
    {
        lock (Gate) Map[Key(chain, product)] = new Entry(price, DateTime.Today.ToString("dd.MM.yyyy"));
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
