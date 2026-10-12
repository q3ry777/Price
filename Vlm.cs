using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OpenCvSharp;

// Локальная нейросеть (VLM) через Ollama: читает ценники на фото и возвращает JSON со всеми ценами.
// Какую цену записать, решают правила программы (Tag.Chosen), а не модель.
static class Vlm
{
    public static readonly string[] Chains = { "Агротек", "Оптовик", "Юкидим", "Красное и Белое", "Бристоль", "неизвестно" };

    public const string SystemPrompt = """
        Ты точно читаешь ценники российских магазинов с фотографий. Отвечай только JSON по заданной схеме.
        Правила:
        - chain — сеть по признакам на ценнике:
          «Агротек»: сверху шапка ООО "Агротек Маркет - СВ", есть «Ед.:» и «Цена:»;
          «Оптовик»: две цены с подписями РОЗНИЧНАЯ и ОПТОВАЯ;
          «Юкидим»: сверху «Макеров А.В. ИП»;
          «Красное и Белое»: QR-код слева внизу, под ценой; название над ценой;
          «Бристоль»: QR-код слева вверху, над ценой; название под ценой;
          иначе «неизвестно».
        - name — название товара целиком, как напечатано: вид товара, бренд, вкус/сорт, вес или объём, жирность %, число слоёв.
          Без названия магазина, юрлица, дат, кодов, слов «Цена», «Ед.», «руб».
        - price — действующая цена: крупная и не зачёркнутая. Если есть «старая» и «новая» цена — новая.
          Если есть цена со скидкой и без скидки — цена со скидкой (не зачёркнутая).
        - old_price — зачёркнутая или «старая» цена, иначе 0.
        - card_price — цена «по карте» / «с картой», иначе 0. no_card_price — цена «без карты», иначе 0.
        - retail_price и wholesale_price — розничная и оптовая цена, иначе 0.
        - assortment — true, если на ценнике написано «в ассортименте» (сокращённо «в асс-те», «в ас-те»).
        - handwritten — true, если ценник написан от руки.
        - barcode — цифры под штрихкодом (8 или 13 цифр), если их видно, иначе пустая строка.
        - readable — false, если ценник обрезан или не читается.
        Цены — числа в рублях, копейки через точку. Копейки часто напечатаны мелко справа сверху:
        крупно «128» и мелко «89» — это 128.89; «144» и «.50» — это 144.5; «189» и «00» — это 189; «670.00 руб.» — это 670.
        Ничего не придумывай: чего не видно — 0 или пустая строка.
        """;

    public const string TagPrompt = "На изображении ценник. Если ценников несколько — читай тот, что в центре, соседние по краям игнорируй.";
    public const string PhotoPrompt = "На фото один или несколько ценников. Верни в tags каждый полностью видимый ценник (слева направо, сверху вниз).";

    public static JsonObject TagSchema() => new()
    {
        ["type"] = "object",
        ["properties"] = new JsonObject
        {
            ["chain"] = new JsonObject { ["type"] = "string", ["enum"] = new JsonArray(Chains.Select(c => (JsonNode)c).ToArray()) },
            ["name"] = new JsonObject { ["type"] = "string" },
            ["price"] = new JsonObject { ["type"] = "number" },
            ["old_price"] = new JsonObject { ["type"] = "number" },
            ["card_price"] = new JsonObject { ["type"] = "number" },
            ["no_card_price"] = new JsonObject { ["type"] = "number" },
            ["retail_price"] = new JsonObject { ["type"] = "number" },
            ["wholesale_price"] = new JsonObject { ["type"] = "number" },
            ["assortment"] = new JsonObject { ["type"] = "boolean" },
            ["handwritten"] = new JsonObject { ["type"] = "boolean" },
            ["barcode"] = new JsonObject { ["type"] = "string" },
            ["readable"] = new JsonObject { ["type"] = "boolean" },
        },
        ["required"] = new JsonArray("chain", "name", "price", "old_price", "card_price", "no_card_price",
                                     "retail_price", "wholesale_price", "assortment", "handwritten", "barcode", "readable")
    };

    public static JsonObject PhotoSchema() => new()
    {
        ["type"] = "object",
        ["properties"] = new JsonObject { ["tags"] = new JsonObject { ["type"] = "array", ["items"] = TagSchema() } },
        ["required"] = new JsonArray("tags")
    };

    // Ответ модели по одному ценнику.
    public record Tag(string Chain, string Name, decimal Price, decimal Old, decimal Card, decimal NoCard,
                      decimal Retail, decimal Wholesale, bool Assort, bool Hand, string Barcode, bool Readable)
    {
        // Какую цену записать — правилами программы, а не моделью.
        public decimal? Chosen =>
            !Readable ? null : Retail > 0 ? Retail : NoCard > 0 ? NoCard : Price > 0 ? Price : null;

        public string Extra()
        {
            var p = new List<string>();
            if (Old > 0) p.Add($"старая {Old}");
            if (Card > 0) p.Add($"по карте {Card}");
            if (NoCard > 0) p.Add($"без карты {NoCard}");
            if (Retail > 0) p.Add($"розн. {Retail}");
            if (Wholesale > 0) p.Add($"опт. {Wholesale}");
            if (Assort) p.Add("в ассортименте");
            if (Hand) p.Add("от руки");
            if (Barcode.Length > 0) p.Add("ШК " + Barcode);
            if (!Readable) p.Add("не читается");
            return string.Join(", ", p);
        }
    }


    public const string DefaultModel = "qwen3-vl:8b-instruct";
    public static string Url = "http://localhost:11434";
    public static readonly HashSet<string> Thinking = new(); // модели с режимом «рассуждений» — для теста он выключается
    public static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(10) };

    public static byte[] Jpg(Mat m, double k, int q)
    {
        using var sized = Math.Abs(k - 1) < 0.01 ? m.Clone()
            : m.Resize(new OpenCvSharp.Size(0, 0), k, k, k > 1 ? InterpolationFlags.Cubic : InterpolationFlags.Area);
        Cv2.ImEncode(".jpg", sized, out var buf, new ImageEncodingParam(ImwriteFlags.JpegQuality, q));
        return buf;
    }

    public static byte[] Encode(string path, int maxSide)
    {
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        return Jpg(src, Math.Min(1.0, (double)maxSide / Math.Max(src.Width, src.Height)), 90);
    }

    // ---------- Ollama ----------
    public static async Task<bool> IsVision(string model)
    {
        try
        {
            var body = new JsonObject { ["model"] = model };
            using var resp = await Http.PostAsync(Url + "/api/show", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
            var j = JsonNode.Parse(await resp.Content.ReadAsStringAsync());
            var caps = j?["capabilities"]?.AsArray().Select(x => x?.ToString()).ToList();
            if (caps != null && caps.Contains("thinking")) Thinking.Add(model);
            if (caps != null) return caps.Contains("vision");
        }
        catch { }
        return Regex.IsMatch(model, @"vl|vision|gemma3|minicpm-v|llava|mistral-small3", RegexOptions.IgnoreCase);
    }

    public static async Task<double> Warmup(string model)
    {
        var sw = Stopwatch.StartNew();
        var body = new JsonObject { ["model"] = model, ["keep_alive"] = "30m" };
        using var resp = await Http.PostAsync(Url + "/api/generate", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        resp.EnsureSuccessStatusCode();
        return sw.Elapsed.TotalSeconds;
    }

    public static async Task Unload(string model)
    {
        try
        {
            var body = new JsonObject { ["model"] = model, ["keep_alive"] = 0 };
            using var resp = await Http.PostAsync(Url + "/api/generate", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        }
        catch { }
    }

    public static async Task<string> Chat(string model, string prompt, byte[] jpeg, JsonObject schema, int ctx = 8192)
    {
        var body = new JsonObject
        {
            ["model"] = model,
            ["stream"] = false,
            ["keep_alive"] = "30m",
            ["format"] = schema,
            ["options"] = new JsonObject { ["temperature"] = 0, ["num_ctx"] = ctx, ["num_predict"] = ctx > 8192 ? 3000 : 600 },
            ["messages"] = new JsonArray
            {
                new JsonObject { ["role"] = "system", ["content"] = SystemPrompt },
                new JsonObject { ["role"] = "user", ["content"] = prompt, ["images"] = new JsonArray(Convert.ToBase64String(jpeg)) }
            }
        };
        if (Thinking.Contains(model)) body["think"] = false;
        using var resp = await Http.PostAsync(Url + "/api/chat", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        var text = await resp.Content.ReadAsStringAsync();
        if (!resp.IsSuccessStatusCode) throw new Exception($"{(int)resp.StatusCode}: {text}");
        var content = JsonNode.Parse(text)?["message"]?["content"]?.ToString() ?? "";
        // на случай, если модель обернула JSON в ```json … ```
        var m = Regex.Match(content, @"\{[\s\S]*\}");
        return m.Success ? m.Value : content;
    }

    public static Tag ParseTag(JsonNode? j)
    {
        decimal D(string k)
        {
            var n = j?[k];
            if (n == null) return 0;
            try
            {
                if (n.GetValueKind() == JsonValueKind.Number) return Math.Round(n.GetValue<decimal>(), 2);
                var s = n.ToString().Replace(" ", "").Replace(',', '.');
                return decimal.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? Math.Round(v, 2) : 0;
            }
            catch { return 0; }
        }
        bool B(string k) { try { return j?[k]?.GetValue<bool>() ?? false; } catch { return false; } }
        string S(string k) => j?[k]?.ToString().Trim() ?? "";
        bool readable = j?["readable"] == null || B("readable");
        return new Tag(S("chain"), S("name"), D("price"), D("old_price"), D("card_price"), D("no_card_price"),
                       D("retail_price"), D("wholesale_price"), B("assortment"), B("handwritten"),
                       Regex.Replace(S("barcode"), @"\D", ""), readable);
    }


    // Сходство названий: общие основы слов (5 букв) и числа, коэффициент Дайса.
    public static double Sim(string a, string b)
    {
        static HashSet<string> St(string s) => Regex.Matches((s ?? "").ToUpperInvariant().Replace('Ё', 'Е'), @"[А-ЯA-Z]{2,}|\d+(?:[.,]\d+)?")
            .Select(m => char.IsDigit(m.Value[0]) ? m.Value.Replace(',', '.') : (m.Value.Length > 5 ? m.Value[..5] : m.Value)).ToHashSet();
        var x = St(a); var y = St(b);
        if (x.Count == 0 || y.Count == 0) return 0;
        return 2.0 * x.Intersect(y).Count() / (x.Count + y.Count);
    }


    // ---------- работа в программе ----------
    // Проверка перед запуском: null — Ollama отвечает и модель скачана, иначе текст проблемы.
    public static async Task<string?> Check(string model)
    {
        try { await Http.GetStringAsync(Url + "/api/version"); }
        catch { return "Ollama не запущена или не установлена (winget install Ollama.Ollama)."; }
        try
        {
            var names = await Installed();
            if (!names.Contains(model) && !names.Contains(model + ":latest"))
                return $"Модель {model} не скачана. Скачайте: ollama pull {model}";
            await IsVision(model);
            return null;
        }
        catch (Exception ex) { return ex.Message; }
    }

    public static async Task<List<string>> Installed()
    {
        var j = JsonNode.Parse(await Http.GetStringAsync(Url + "/api/tags"));
        return (j?["models"]?.AsArray() ?? new JsonArray()).Select(m => m?["name"]?.ToString() ?? "").Where(n => n.Length > 0).ToList();
    }

    // Модели, умеющие читать картинки (для списка выбора).
    public static async Task<List<string>> VisionModels()
    {
        var res = new List<string>();
        foreach (var m in await Installed())
            if (await IsVision(m)) res.Add(m);
        return res;
    }

    // Видеокарта одна — запросы к модели по очереди.
    static readonly SemaphoreSlim Gate = new(1);

    // Все ценники на фото целиком (на тесте это точнее, чем по вырезкам).
    public static async Task<List<Tag>> ReadPhoto(string model, string path)
    {
        var jpg = await Task.Run(() => Encode(path, 1600));
        await Gate.WaitAsync();
        try
        {
            var raw = await Chat(model, PhotoPrompt, jpg, PhotoSchema(), 16384);
            return (JsonNode.Parse(raw)?["tags"]?.AsArray() ?? new JsonArray()).Select(ParseTag).Where(t => t.Readable).ToList();
        }
        finally { Gate.Release(); }
    }

    public static string KeyOf(string chain) => chain switch
    {
        "Агротек" => "agrotek", "Оптовик" => "optovik", "Юкидим" => "yukidim",
        "Красное и Белое" => "krasnoe", "Бристоль" => "bristol", _ => ""
    };

    // Объединение с Paddle. Сеть — по правилам Paddle (шапка, положение QR), название и цены — от нейросети.
    // Сверка цены: совпала — пишем; отличаются только копейки — берём Paddle (мелкие копейки он читает надёжнее);
    // иначе — цена нейросети, но ценник уходит на проверку. Ценник, который нашёл только Paddle, тоже на проверку.
    public static List<TagRow> Merge(List<TagRow> paddle, List<Tag> tags, string file, string path)
    {
        string key = paddle.Select(p => p.Key).FirstOrDefault(k => k.Length > 0) ?? "";
        var pr = paddle.Select(p => p.Row)
                       .Where(r => r.Price != null || (!string.IsNullOrWhiteSpace(r.Name) && r.Name != "НЕ НАЙДЕНО")).ToList();
        var used = new HashSet<Row>();
        var res = new List<TagRow>();
        foreach (var t in tags)
        {
            var v = t.Chosen;
            if (v == null && t.Name.Length == 0) continue;
            Row? Best(Func<Row, bool> f) => pr.Where(r => !used.Contains(r) && f(r)).OrderByDescending(r => Sim(r.Name, t.Name)).FirstOrDefault();
            var m = (v == null ? null : Best(r => r.Price == v))
                    ?? (v == null ? null : Best(r => r.Price != null && Math.Floor(r.Price.Value) == Math.Floor(v.Value)))
                    ?? Best(r => Sim(r.Name, t.Name) >= 0.5);
            if (m != null) used.Add(m);

            decimal? price = v;
            bool doubt = false;
            string why = "";
            if (m?.Price is decimal p)
            {
                if (v == null) price = p;
                else if (p != v)
                {
                    if (Math.Floor(p) == Math.Floor(v.Value)) price = p;
                    else { doubt = true; why = $"нейросеть прочитала {v:0.00}, Paddle — {p:0.00}"; }
                }
            }
            if (price == null) continue;
            string k = key.Length > 0 ? key : KeyOf(t.Chain);
            string ean = m != null && m.Ean.Length > 0 ? m.Ean : Ean.Valid(t.Barcode) ? t.Barcode : "";
            res.Add(new TagRow(k, new Row(file, t.Name.Length > 0 ? t.Name : m?.Name ?? "", price, m?.Code ?? "", m?.Box, path,
                m?.AnchorH ?? 0, t.Assort || (m?.Assort ?? false), (t.Card > 0 && t.NoCard == 0) || ((m?.Card ?? false) && t.NoCard == 0),
                ean, doubt, why)));
        }
        foreach (var r in pr.Where(r => !used.Contains(r) && r.Price != null && r.Name.Length >= 5 && r.Name != "НЕ НАЙДЕНО"))
            if (!res.Any(x => x.Row.Price == r.Price && Sim(x.Row.Name, r.Name) >= 0.4))
                res.Add(new TagRow(key, r with { FullPath = path, Doubt = true, Why = "ценник нашёл только Paddle, нейросеть его не увидела" }));
        return res.Count > 0 ? res : paddle;
    }

    // Модели, загруженные сейчас в память (видеокарту).
    public static async Task<List<string>> Loaded()
    {
        var j = JsonNode.Parse(await Http.GetStringAsync(Url + "/api/ps"));
        return (j?["models"]?.AsArray() ?? new JsonArray()).Select(m => m?["name"]?.ToString() ?? "").Where(n => n.Length > 0).ToList();
    }

    // Выгрузить из видеопамяти все загруженные модели. Возвращает, сколько было выгружено.
    public static async Task<int> UnloadAll()
    {
        var models = await Loaded();
        foreach (var m in models) await Unload(m);
        return models.Count;
    }
}
