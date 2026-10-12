using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using OpenCvSharp;

// Тест локальных нейросетей (VLM через Ollama) на ваших фото. Обычная работа программы не меняется.
//   PriceTagOcr.exe --vlm-test <папка с фото> [--out файл.xlsx] [--models a,b] [--whole] [--limit N] [--url http://localhost:11434]
// 1) Paddle, как сейчас, находит ценники на каждом фото (режим «точный для проблемных»).
// 2) Каждый ценник вырезается и отдаётся каждой модели; модель возвращает JSON со всеми ценами.
// 3) Цена выбирается правилами программы (новая, без карты, розничная).
// 4) Сравнение с эталоном vlm-truth.csv (рядом с exe или в папке с фото) и с Paddle, отчёт в Excel.
static class VlmTest
{
    [DllImport("kernel32.dll")] static extern bool AllocConsole();

    public static readonly string[] Chains = { "Агротек", "Оптовик", "Юкидим", "Красное и Белое", "Бристоль", "неизвестно" };

    static readonly Dictionary<string, string> KeyToChain = new()
    {
        ["agrotek"] = "Агротек", ["optovik"] = "Оптовик", ["yukidim"] = "Юкидим",
        ["krasnoe"] = "Красное и Белое", ["bristol"] = "Бристоль", [""] = "неизвестно"
    };

    const string SystemPrompt = """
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

    const string TagPrompt = "На изображении ценник. Если ценников несколько — читай тот, что в центре, соседние по краям игнорируй.";
    const string PhotoPrompt = "На фото один или несколько ценников. Верни в tags каждый полностью видимый ценник (слева направо, сверху вниз).";

    static JsonObject TagSchema() => new()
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

    static JsonObject PhotoSchema() => new()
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

    sealed class Crop
    {
        public string File = "", Path = "";
        public int No;
        public string PaddleChain = "", PaddleName = "";
        public decimal? PaddlePrice;
        public byte[] Jpeg = Array.Empty<byte>(), Thumb = Array.Empty<byte>();
        public int ThumbW, ThumbH;
        public bool Whole; // ценник не найден Paddle — модели отдаётся всё фото
        public Truth? T;
        public Dictionary<string, (Tag? Tag, double Sec, string Raw)> Res = new();
    }

    public record Truth(string File, string Chain, string Name, decimal? Price);

    static string url = "http://localhost:11434";
    static readonly HashSet<string> Thinking = new(); // модели с режимом «рассуждений» — для теста он выключается
    static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(10) };

    public static void Run(string[] args)
    {
        AllocConsole();
        Console.OutputEncoding = Encoding.UTF8;
        try { Task.Run(() => RunAsync(args)).GetAwaiter().GetResult(); }
        catch (Exception ex)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine("\nОшибка: " + ex.Message);
            Console.ResetColor();
            try { File.AppendAllText(System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                     "PriceTagOcr", "error.log"), $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] vlm-test\n{ex}\n\n"); } catch { }
        }
        Console.WriteLine("\nНажмите Enter, чтобы закрыть окно…");
        Console.ReadLine();
    }

    static async Task RunAsync(string[] args)
    {
        string dir = args.Length > 1 ? args[1] : "";
        string outPath = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                                                $"vlm-test_{DateTime.Now:yyyy-MM-dd_HH-mm}.xlsx");
        var models = new List<string>();
        bool whole = false;
        int limit = int.MaxValue;
        for (int i = 2; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--out" when i + 1 < args.Length: outPath = args[++i]; break;
                case "--models" when i + 1 < args.Length:
                    models = args[++i].Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).ToList(); break;
                case "--whole": whole = true; break;
                case "--limit" when i + 1 < args.Length: limit = int.Parse(args[++i]); break;
                case "--url" when i + 1 < args.Length: url = args[++i].TrimEnd('/'); break;
            }
        }
        if (!Directory.Exists(dir)) throw new Exception($"Папка с фото не найдена: «{dir}».\nЗапуск: PriceTagOcr.exe --vlm-test \"C:\\папка\\с\\фото\"");

        Console.WriteLine($"Тест нейросетей · PriceTagOcr {Application.ProductVersion}");
        Console.WriteLine($"Фото: {dir}\nОтчёт: {outPath}\n");

        // ---- Ollama и модели ----
        try { var v = await Http.GetStringAsync(url + "/api/version"); Console.WriteLine("Ollama: " + JsonNode.Parse(v)?["version"]); }
        catch { throw new Exception($"Ollama не отвечает ({url}). Установите и запустите её: winget install Ollama.Ollama"); }

        var installed = (JsonNode.Parse(await Http.GetStringAsync(url + "/api/tags"))?["models"]?.AsArray() ?? new JsonArray())
                        .Select(m => m?["name"]?.ToString() ?? "").Where(n => n.Length > 0).ToList();
        if (models.Count == 0)
        {
            foreach (var m in installed)
                if (await IsVision(m)) models.Add(m);
        }
        else
        {
            var missing = models.Where(m => !installed.Contains(m) && !installed.Contains(m + ":latest")).ToList();
            if (missing.Count > 0) throw new Exception("Модели не скачаны: " + string.Join(", ", missing) + "\nСкачайте: ollama pull <модель>");
            foreach (var m in models) await IsVision(m);
        }
        if (models.Count == 0)
            throw new Exception("Нет моделей, умеющих читать картинки. Скачайте, например: ollama pull qwen3-vl:8b-instruct");
        Console.WriteLine("Модели: " + string.Join(", ", models) + "\n");

        // ---- эталон ----
        var truth = LoadTruth(dir);
        Console.WriteLine(truth.Count > 0
            ? $"Эталон: {truth.Count} ценников на {truth.Select(t => t.File).Distinct(StringComparer.OrdinalIgnoreCase).Count()} фото"
            : "Эталон не найден (vlm-truth.csv) — будет только сравнение с Paddle.");

        // ---- Paddle: ценники и вырезки ----
        var exts = new[] { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp" };
        var files = Directory.EnumerateFiles(dir)
            .Where(f => exts.Contains(System.IO.Path.GetExtension(f).ToLowerInvariant()))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase).Take(limit).ToList();
        if (files.Count == 0) throw new Exception("В папке нет фото.");

        Ocr.Mode = OcrMode.AccurateForProblems;
        var crops = new List<Crop>();
        var sw = Stopwatch.StartNew();
        Console.WriteLine($"\n[1] Paddle: {files.Count} фото");
        for (int i = 0; i < files.Count; i++)
        {
            var f = files[i];
            Console.Write($"\r    {i + 1}/{files.Count}  {System.IO.Path.GetFileName(f)}".PadRight(70));
            try { crops.AddRange(await MakeCrops(f)); }
            catch (Exception ex) { Console.WriteLine($"\n    пропущено {System.IO.Path.GetFileName(f)}: {ex.Message}"); }
        }
        double paddleSec = sw.Elapsed.TotalSeconds;
        Console.WriteLine($"\r    готово: {crops.Count} ценников за {paddleSec:0} с".PadRight(70));

        // ---- модели по очереди (без перезагрузки моделей в видеопамяти) ----
        var load = new Dictionary<string, double>();
        var photo = new Dictionary<string, List<(string File, List<Tag> Tags, double Sec, string Raw)>>();
        int step = 2;
        foreach (var model in models)
        {
            Console.WriteLine($"\n[{step++}] {model}: загрузка…");
            try { load[model] = await Warmup(model); }
            catch (Exception ex) { Console.WriteLine($"    не загрузилась, пропускаю: {ex.Message}"); continue; }
            Console.WriteLine($"    загружена за {load[model]:0.0} с");
            var swm = Stopwatch.StartNew();
            int fails = 0;
            for (int i = 0; i < crops.Count; i++)
            {
                var c = crops[i];
                string eta = i > 0 ? $"  осталось ~{swm.Elapsed.TotalMinutes / i * (crops.Count - i):0.0} мин" : "";
                Console.Write($"\r    ценник {i + 1}/{crops.Count}{eta}  {c.File}".PadRight(90));
                var t0 = Stopwatch.StartNew();
                try
                {
                    var raw = await Chat(model, TagPrompt, c.Jpeg, TagSchema());
                    c.Res[model] = (ParseTag(JsonNode.Parse(raw)), t0.Elapsed.TotalSeconds, raw);
                    fails = 0;
                }
                catch (Exception ex)
                {
                    c.Res[model] = (null, t0.Elapsed.TotalSeconds, "ошибка: " + ex.Message);
                    if (++fails >= 5) { Console.WriteLine($"\n    {model}: 5 ошибок подряд, модель пропущена ({ex.Message})"); break; }
                }
            }
            Console.WriteLine($"\r    готово".PadRight(70));

            if (whole)
            {
                var list = new List<(string, List<Tag>, double, string)>();
                for (int i = 0; i < files.Count; i++)
                {
                    Console.Write($"\r    фото целиком {i + 1}/{files.Count}".PadRight(70));
                    var t0 = Stopwatch.StartNew();
                    try
                    {
                        var jpg = Encode(files[i], 1600);
                        var raw = await Chat(model, PhotoPrompt, jpg, PhotoSchema(), 16384);
                        var tags = (JsonNode.Parse(raw)?["tags"]?.AsArray() ?? new JsonArray()).Select(ParseTag).ToList();
                        list.Add((System.IO.Path.GetFileName(files[i]), tags, t0.Elapsed.TotalSeconds, raw));
                    }
                    catch (Exception ex) { list.Add((System.IO.Path.GetFileName(files[i]), new List<Tag>(), t0.Elapsed.TotalSeconds, "ошибка: " + ex.Message)); }
                }
                photo[model] = list;
                Console.WriteLine($"\r    фото целиком: готово".PadRight(70));
            }
            await Unload(model);
        }

        // ---- отчёт ----
        Console.WriteLine("\nСохраняю отчёт…");
        var summary = Report(outPath, crops, models, load, paddleSec, files.Count, truth, photo);
        Console.WriteLine("\n" + summary);
        Console.WriteLine($"\nОтчёт: {outPath}");
        try { Process.Start(new ProcessStartInfo(outPath) { UseShellExecute = true }); } catch { }
    }

    // ---------- Paddle и вырезки ----------
    static async Task<List<Crop>> MakeCrops(string path)
    {
        var tags = await Ocr.Recognize(path);
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        var res = new List<Crop>();
        int no = 0;
        foreach (var tr in tags)
        {
            var r = tr.Row;
            Mat? roi = null;
            bool wholeImg = r.Box == null;
            if (!wholeImg)
            {
                double w = r.Box!.R - r.Box.L, h = r.Box.B - r.Box.T;
                int x0 = (int)Math.Max(0, r.Box.L - w * 0.25), y0 = (int)Math.Max(0, r.Box.T - h * 0.35);
                int x1 = (int)Math.Min(src.Width, r.Box.R + w * 0.25), y1 = (int)Math.Min(src.Height, r.Box.B + h * 0.35);
                if (x1 - x0 >= 20 && y1 - y0 >= 20) roi = new Mat(src, new OpenCvSharp.Rect(x0, y0, x1 - x0, y1 - y0));
                else wholeImg = true;
            }
            roi ??= src.Clone();
            using (roi)
            {
                var c = new Crop
                {
                    File = System.IO.Path.GetFileName(path), Path = path, No = ++no, Whole = wholeImg,
                    PaddleChain = KeyToChain.GetValueOrDefault(tr.Key, tr.Key),
                    PaddleName = r.Name == "НЕ НАЙДЕНО" ? "" : r.Name, PaddlePrice = r.Price,
                };
                // для модели: длинная сторона 896–1280 px (мелкие увеличиваем, большие уменьшаем)
                int L = Math.Max(roi.Width, roi.Height);
                double k = wholeImg ? Math.Min(1.0, 1600.0 / L) : Math.Clamp(L, 896, 1280) / (double)L;
                c.Jpeg = Jpg(roi, k, 90);
                // миниатюра для отчёта
                double kt = Math.Min(240.0 / roi.Width, 180.0 / roi.Height);
                c.Thumb = Jpg(roi, kt, 80);
                c.ThumbW = Math.Max(1, (int)(roi.Width * kt)); c.ThumbH = Math.Max(1, (int)(roi.Height * kt));
                res.Add(c);
            }
        }
        return res;
    }

    static byte[] Jpg(Mat m, double k, int q)
    {
        using var sized = Math.Abs(k - 1) < 0.01 ? m.Clone()
            : m.Resize(new OpenCvSharp.Size(0, 0), k, k, k > 1 ? InterpolationFlags.Cubic : InterpolationFlags.Area);
        Cv2.ImEncode(".jpg", sized, out var buf, new ImageEncodingParam(ImwriteFlags.JpegQuality, q));
        return buf;
    }

    static byte[] Encode(string path, int maxSide)
    {
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        return Jpg(src, Math.Min(1.0, (double)maxSide / Math.Max(src.Width, src.Height)), 90);
    }

    // ---------- Ollama ----------
    static async Task<bool> IsVision(string model)
    {
        try
        {
            var body = new JsonObject { ["model"] = model };
            using var resp = await Http.PostAsync(url + "/api/show", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
            var j = JsonNode.Parse(await resp.Content.ReadAsStringAsync());
            var caps = j?["capabilities"]?.AsArray().Select(x => x?.ToString()).ToList();
            if (caps != null && caps.Contains("thinking")) Thinking.Add(model);
            if (caps != null) return caps.Contains("vision");
        }
        catch { }
        return Regex.IsMatch(model, @"vl|vision|gemma3|minicpm-v|llava|mistral-small3", RegexOptions.IgnoreCase);
    }

    static async Task<double> Warmup(string model)
    {
        var sw = Stopwatch.StartNew();
        var body = new JsonObject { ["model"] = model, ["keep_alive"] = "30m" };
        using var resp = await Http.PostAsync(url + "/api/generate", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        resp.EnsureSuccessStatusCode();
        return sw.Elapsed.TotalSeconds;
    }

    static async Task Unload(string model)
    {
        try
        {
            var body = new JsonObject { ["model"] = model, ["keep_alive"] = 0 };
            using var resp = await Http.PostAsync(url + "/api/generate", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        }
        catch { }
    }

    static async Task<string> Chat(string model, string prompt, byte[] jpeg, JsonObject schema, int ctx = 8192)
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
        using var resp = await Http.PostAsync(url + "/api/chat", new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"));
        var text = await resp.Content.ReadAsStringAsync();
        if (!resp.IsSuccessStatusCode) throw new Exception($"{(int)resp.StatusCode}: {text}");
        var content = JsonNode.Parse(text)?["message"]?["content"]?.ToString() ?? "";
        // на случай, если модель обернула JSON в ```json … ```
        var m = Regex.Match(content, @"\{[\s\S]*\}");
        return m.Success ? m.Value : content;
    }

    static Tag ParseTag(JsonNode? j)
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

    // ---------- эталон ----------
    // vlm-truth.csv: файл;сеть;название;цена (UTF-8). Берётся из папки с фото, иначе рядом с программой.
    static List<Truth> LoadTruth(string dir)
    {
        var path = new[] { System.IO.Path.Combine(dir, "vlm-truth.csv"), System.IO.Path.Combine(AppContext.BaseDirectory, "vlm-truth.csv") }
                   .FirstOrDefault(File.Exists);
        var res = new List<Truth>();
        if (path == null) return res;
        foreach (var line in File.ReadAllLines(path, Encoding.UTF8).Skip(1))
        {
            var p = line.Split(';');
            if (p.Length < 4 || p[0].Trim().Length == 0) continue;
            decimal? price = decimal.TryParse(p[3].Trim().Replace(',', '.'), NumberStyles.Any, CultureInfo.InvariantCulture, out var v) ? v : null;
            res.Add(new Truth(p[0].Trim(), p[1].Trim(), p[2].Trim(), price));
        }
        return res;
    }

    // Вырезка ↔ эталон: лучший эталонный ценник того же фото по сходству названия (у любого источника)
    // плюс совпадение цены. Одинаково для всех моделей, поэтому сравнение честное.
    static void ReassignTruth(List<Crop> crops, List<Truth> truth, List<string> models)
    {
        foreach (var g in crops.GroupBy(c => c.File, StringComparer.OrdinalIgnoreCase))
        {
            var ts = truth.Where(t => t.File.Equals(g.Key, StringComparison.OrdinalIgnoreCase)).ToList();
            if (ts.Count == 0) continue;
            if (ts.Count == 1 && g.Count() == 1) { g.First().T = ts[0]; continue; }
            foreach (var c in g)
            {
                var names = new List<string> { c.PaddleName };
                var prices = new List<decimal?> { c.PaddlePrice };
                foreach (var m in models)
                    if (c.Res.TryGetValue(m, out var r) && r.Tag != null) { names.Add(r.Tag.Name); prices.Add(r.Tag.Chosen); }
                Truth? best = null; double bs = 0;
                foreach (var t in ts)
                {
                    double s = names.Max(n => Sim(n, t.Name));
                    int votes = prices.Count(p => p != null && t.Price != null && p == t.Price);
                    s += Math.Min(votes, 2) * 0.25;
                    if (s > bs) { bs = s; best = t; }
                }
                c.T = bs >= 0.35 ? best : null;
            }
        }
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

    static bool Eq(decimal? a, decimal? b) => a != null && b != null && Math.Abs(a.Value - b.Value) < 0.005m;

    // ---------- отчёт ----------
    static string Report(string outPath, List<Crop> crops, List<string> models, Dictionary<string, double> load, double paddleSec,
                         int nFiles, List<Truth> truth, Dictionary<string, List<(string File, List<Tag> Tags, double Sec, string Raw)>> photo)
    {
        ReassignTruth(crops, truth, models);
        using var wb = new XLWorkbook();
        var green = XLColor.FromHtml("#C6EFCE"); var red = XLColor.FromHtml("#FFC7CE"); var yellow = XLColor.FromHtml("#FFEB9C");

        // --- Сводка ---
        var s = wb.AddWorksheet("Сводка");
        var withT = crops.Where(c => c.T?.Price != null).ToList();
        var sb = new StringBuilder();
        string[] head = { "Источник", "Ценников", "С ценой", "Цена верна", "% верных цен", "Название ≥70%", "Сеть верна",
                          "Совпало с Paddle", "…из них верно", "Не совпало: модель права", "Не совпало: Paddle прав",
                          "Сек на ценник", "Загрузка, с" };
        for (int i = 0; i < head.Length; i++) s.Cell(1, i + 1).Value = head[i];
        s.Row(1).Style.Font.Bold = true;
        int row = 2;

        void Line(string src, Func<Crop, (string Chain, string Name, decimal? Price)?> get, double secPerTag, double loadSec, bool isPaddle)
        {
            int n = crops.Count(c => get(c) != null);
            int withPrice = crops.Count(c => get(c)?.Price != null);
            int ok = withT.Count(c => Eq(get(c)?.Price, c.T!.Price));
            int nameOk = crops.Count(c => c.T is { Name.Length: > 0 } && get(c) is { } g && Sim(g.Name, c.T.Name) >= 0.7);
            int chainOk = crops.Count(c => c.T != null && get(c) is { } g && g.Chain == c.T.Chain);
            int nT = crops.Count(c => c.T is { Name.Length: > 0 });
            int nC = crops.Count(c => c.T != null);
            int agree = 0, agreeOk = 0, disModel = 0, disPaddle = 0;
            if (!isPaddle)
                foreach (var c in crops)
                {
                    var g = get(c);
                    if (g?.Price == null || c.PaddlePrice == null) continue;
                    if (Eq(g.Value.Price, c.PaddlePrice)) { agree++; if (c.T?.Price != null && Eq(g.Value.Price, c.T.Price)) agreeOk++; }
                    else if (c.T?.Price != null)
                    {
                        if (Eq(g.Value.Price, c.T.Price)) disModel++;
                        else if (Eq(c.PaddlePrice, c.T.Price)) disPaddle++;
                    }
                }
            s.Cell(row, 1).Value = src;
            s.Cell(row, 2).Value = n;
            s.Cell(row, 3).Value = withPrice;
            s.Cell(row, 4).Value = withT.Count > 0 ? $"{ok} из {withT.Count}" : "—";
            if (withT.Count > 0) { s.Cell(row, 5).Value = Math.Round(100.0 * ok / withT.Count, 1); }
            s.Cell(row, 6).Value = nT > 0 ? $"{nameOk} из {nT}" : "—";
            s.Cell(row, 7).Value = nC > 0 ? $"{chainOk} из {nC}" : "—";
            if (!isPaddle)
            {
                s.Cell(row, 8).Value = agree;
                s.Cell(row, 9).Value = withT.Count > 0 ? agreeOk : 0;
                s.Cell(row, 10).Value = disModel;
                s.Cell(row, 11).Value = disPaddle;
            }
            s.Cell(row, 12).Value = Math.Round(secPerTag, 2);
            if (loadSec > 0) s.Cell(row, 13).Value = Math.Round(loadSec, 1);
            sb.AppendLine($"{src,-34} цена верна: {(withT.Count > 0 ? $"{ok}/{withT.Count} ({100.0 * ok / withT.Count:0}%)" : "—"),-14} " +
                          $"название≥70%: {(nT > 0 ? $"{nameOk}/{nT}" : "—"),-8} {secPerTag:0.00} с/ценник");
            row++;
        }

        Line("Paddle (как сейчас)", c => (c.PaddleChain, c.PaddleName, c.PaddlePrice), crops.Count > 0 ? paddleSec / crops.Count : 0, 0, true);
        foreach (var m in models)
        {
            var times = crops.Where(c => c.Res.ContainsKey(m)).Select(c => c.Res[m].Sec).ToList();
            Line(m, c => c.Res.TryGetValue(m, out var rr) && rr.Tag != null ? (rr.Tag.Chain, rr.Tag.Name, rr.Tag.Chosen) : null,
                 times.Count > 0 ? times.Average() : 0, load.GetValueOrDefault(m), false);
        }
        row += 1;
        var notes = new[]
        {
            $"Фото: {nFiles}, ценников найдено Paddle: {crops.Count}, из них с эталоном: {crops.Count(c => c.T != null)}.",
            truth.Count > 0 ? $"Эталонных ценников, которые Paddle не нашёл: {truth.Count(t => t.Price != null && !crops.Any(c => c.T == t))} (видны только при --whole)." : "Эталона нет.",
            "«Совпало с Paddle» — модель и Paddle прочитали одну цену: такие ценники в будущем пишутся автоматически.",
            "«Не совпало» — в будущем такие ценники уходят на проверку; видно, кто из них был прав.",
            "Время Paddle — на ценник, включая точный проход для проблемных фото."
        };
        foreach (var n in notes) s.Cell(row++, 1).Value = n;
        s.Column(1).Width = 40; s.Columns(2, head.Length).Width = 14; s.Row(1).Style.Alignment.WrapText = true;

        // --- Ценники ---
        var w = wb.AddWorksheet("Ценники");
        var hdr = new List<string> { "Фото", "№", "Ценник", "Эталон: сеть", "Эталон: название", "Эталон: цена",
                                     "Paddle: сеть", "Paddle: название", "Paddle: цена" };
        foreach (var m in models) hdr.AddRange(new[] { $"{m}: сеть", $"{m}: название", $"{m}: цена", $"{m}: доп." });
        for (int i = 0; i < hdr.Count; i++) w.Cell(1, i + 1).Value = hdr[i];
        w.Row(1).Style.Font.Bold = true; w.Row(1).Style.Alignment.WrapText = true;
        w.Column(3).Width = 36;
        int r = 2;
        foreach (var c in crops)
        {
            w.Cell(r, 1).Value = c.File + (c.Whole ? " (всё фото)" : "");
            w.Cell(r, 2).Value = c.No;
            try
            {
                w.AddPicture(new MemoryStream(c.Thumb), ClosedXML.Excel.Drawings.XLPictureFormat.Jpeg)
                 .MoveTo(w.Cell(r, 3)).WithSize(c.ThumbW, c.ThumbH);
                w.Row(r).Height = Math.Max(20, c.ThumbH * 0.75 + 4);
            }
            catch { }
            if (c.T != null)
            {
                w.Cell(r, 4).Value = c.T.Chain; w.Cell(r, 5).Value = c.T.Name;
                if (c.T.Price != null) w.Cell(r, 6).Value = (double)c.T.Price.Value;
            }
            int col = 7;
            void Put(string chain, string name, decimal? price)
            {
                w.Cell(r, col).Value = chain;
                if (c.T != null) w.Cell(r, col).Style.Fill.BackgroundColor = chain == c.T.Chain ? green : red;
                w.Cell(r, col + 1).Value = name;
                if (c.T is { Name.Length: > 0 }) w.Cell(r, col + 1).Style.Fill.BackgroundColor = Sim(name, c.T.Name) >= 0.7 ? green : Sim(name, c.T.Name) >= 0.4 ? yellow : red;
                if (price != null) w.Cell(r, col + 2).Value = (double)price.Value;
                if (c.T?.Price != null) w.Cell(r, col + 2).Style.Fill.BackgroundColor = Eq(price, c.T.Price) ? green : red;
                else if (price != null && c.PaddlePrice != null && col > 7 && !Eq(price, c.PaddlePrice))
                    w.Cell(r, col + 2).Style.Fill.BackgroundColor = yellow;
            }
            Put(c.PaddleChain, c.PaddleName, c.PaddlePrice);
            col += 3;
            foreach (var m in models)
            {
                if (c.Res.TryGetValue(m, out var res) && res.Tag != null)
                {
                    Put(res.Tag.Chain, res.Tag.Name, res.Tag.Chosen);
                    w.Cell(r, col + 3).Value = res.Tag.Extra();
                }
                else if (c.Res.TryGetValue(m, out var e)) w.Cell(r, col + 1).Value = e.Raw;
                col += 4;
            }
            w.Row(r).Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            r++;
        }
        for (int i = 4; i <= hdr.Count; i++) w.Column(i).Width = hdr[i - 1].Contains("название") ? 34 : hdr[i - 1].Contains("доп.") ? 22 : 12;
        w.Columns(4, hdr.Count).Style.Alignment.WrapText = true;
        w.SheetView.FreezeRows(1);

        // --- Фото целиком ---
        if (photo.Count > 0)
        {
            var p = wb.AddWorksheet("Фото целиком");
            p.Cell(1, 1).Value = "Модель"; p.Cell(1, 2).Value = "Фото"; p.Cell(1, 3).Value = "Ценников"; p.Cell(1, 4).Value = "Верных цен из эталона";
            p.Cell(1, 5).Value = "Сек"; p.Cell(1, 6).Value = "Ответ (название — цена)";
            p.Row(1).Style.Font.Bold = true;
            int pr = 2;
            foreach (var (m, list) in photo)
            {
                int okAll = 0, tAll = 0;
                foreach (var (file, tags, sec, raw) in list)
                {
                    var ts = truth.Where(t => t.File.Equals(file, StringComparison.OrdinalIgnoreCase) && t.Price != null).ToList();
                    int ok = ts.Count(t => tags.Any(g => Eq(g.Chosen, t.Price) && Sim(g.Name, t.Name) >= 0.4));
                    okAll += ok; tAll += ts.Count;
                    p.Cell(pr, 1).Value = m; p.Cell(pr, 2).Value = file; p.Cell(pr, 3).Value = tags.Count;
                    if (ts.Count > 0) p.Cell(pr, 4).Value = $"{ok} из {ts.Count}";
                    p.Cell(pr, 5).Value = Math.Round(sec, 1);
                    p.Cell(pr, 6).Value = tags.Count > 0 ? string.Join("\n", tags.Select(g => $"{g.Name} — {g.Chosen}")) : raw;
                    pr++;
                }
                sb.AppendLine($"{m + " (фото целиком)",-34} верных цен: {okAll}/{tAll}");
                s.Cell(row++, 1).Value = $"{m}, фото целиком: верных цен {okAll} из {tAll}, {list.Average(x => x.Sec):0.0} с на фото";
            }
            p.Column(6).Width = 80; p.Column(6).Style.Alignment.WrapText = true;
            p.Column(1).Width = 26; p.Column(2).Width = 36; p.Columns(3, 5).Width = 12;
        }

        // --- Ответы моделей ---
        var a = wb.AddWorksheet("Ответы моделей");
        a.Cell(1, 1).Value = "Модель"; a.Cell(1, 2).Value = "Фото"; a.Cell(1, 3).Value = "№"; a.Cell(1, 4).Value = "Сек"; a.Cell(1, 5).Value = "JSON";
        a.Row(1).Style.Font.Bold = true;
        int ar = 2;
        foreach (var m in models)
            foreach (var c in crops)
                if (c.Res.TryGetValue(m, out var res))
                {
                    a.Cell(ar, 1).Value = m; a.Cell(ar, 2).Value = c.File; a.Cell(ar, 3).Value = c.No;
                    a.Cell(ar, 4).Value = Math.Round(res.Sec, 2); a.Cell(ar, 5).Value = res.Raw.Length > 32000 ? res.Raw[..32000] : res.Raw;
                    ar++;
                }
        a.Column(1).Width = 26; a.Column(2).Width = 36; a.Columns(3, 4).Width = 8; a.Column(5).Width = 120;

        wb.SaveAs(outPath);
        return sb.ToString();
    }
}
