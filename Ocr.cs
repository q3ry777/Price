using System.Globalization;
using System.Text.RegularExpressions;
using OpenCvSharp;
using Sdcb.PaddleInference;
using Sdcb.PaddleOCR;
using Sdcb.PaddleOCR.Models;
using Sdcb.PaddleOCR.Models.Details;
using Sdcb.PaddleOCR.Models.Local;

sealed record W(string Text, double Left, double Top, double Right, double Bottom)
{
    public double Cx => (Left + Right) / 2;
    public double Cy => (Top + Bottom) / 2;
    public double H => Bottom - Top;
}

record TagRow(string Key, Row Row);

// Модели загружаются в память: нативный Paddle падает на путях с кириллицей
// (например ...\OneDrive\Документы\...), поэтому файлы читает .NET, а движку отдаются байты.
sealed class MemoryRecModel : FileRecognizationModel
{
    readonly byte[] program, parameters;

    public MemoryRecModel(string dir) : base(dir, "", ModelVersion.V5)
    {
        program = File.ReadAllBytes(Path.Combine(dir, "inference.json"));
        parameters = File.ReadAllBytes(Path.Combine(dir, "inference.pdiparams"));
    }

    public override PaddleConfig CreateConfig()
    {
        var c = PaddleConfig.FromMemoryModel(program, parameters);
        c.NewExecutorEnabled = true;
        return c;
    }
}

sealed class MemoryDetModel : FileDetectionModel
{
    readonly byte[] program, parameters;

    public MemoryDetModel(string dir) : base(dir, ModelVersion.V5)
    {
        program = File.ReadAllBytes(Path.Combine(dir, "inference.json"));
        parameters = File.ReadAllBytes(Path.Combine(dir, "inference.pdiparams"));
    }

    public override PaddleConfig CreateConfig()
    {
        var c = PaddleConfig.FromMemoryModel(program, parameters);
        c.NewExecutorEnabled = true;
        return c;
    }
}

enum OcrMode { Normal, AccurateForProblems, AccurateAll }

// Распознавание текста: PaddleOCR (PP-OCRv5, модель для русского языка), полностью офлайн.
// Обычный режим: лёгкий детектор строк (mobile), фото ужимается до 1600 px.
// Точный режим: крупный детектор (server), фото до 2560 px, каждый ценник повторно распознаётся с увеличением.
static class Ocr
{
    public static OcrMode Mode = OcrMode.Normal;

    const string Base = "https://paddle-model-ecology.bj.bcebos.com/paddlex/official_inference_model/paddle3.0.0/";
    static readonly string[] ModelFiles = { "inference.json", "inference.pdiparams", "inference.yml" };

    static bool ModelReady(string dir) => ModelFiles.All(f => File.Exists(Path.Combine(dir, f)));

    // Модель лежит в сборке (models\<name>); если её нет (запуск из исходников) — скачивается один раз в %APPDATA%.
    static string ModelDir(string name, string tar)
    {
        string bundled = Path.Combine(AppContext.BaseDirectory, "models", name);
        if (ModelReady(bundled)) return bundled;
        string cache = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                    "PriceTagOcr", "models", name);
        if (ModelReady(cache)) return cache;
        try
        {
            Directory.CreateDirectory(cache);
            using var http = new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
            using var stream = http.GetStreamAsync(Base + tar).GetAwaiter().GetResult();
            using var reader = new System.Formats.Tar.TarReader(stream);
            System.Formats.Tar.TarEntry? e;
            while ((e = reader.GetNextEntry()) != null)
            {
                var fn = Path.GetFileName(e.Name);
                if (e.DataStream != null && ModelFiles.Contains(fn))
                    e.ExtractToFile(Path.Combine(cache, fn), true);
            }
        }
        catch (Exception ex)
        {
            throw new Exception($"Не удалось скачать модель {name}: {ex.Message}. Скачайте готовую сборку со страницы Releases — модели там уже есть.");
        }
        if (!ModelReady(cache)) throw new Exception($"Модель {name} скачана не полностью.");
        return cache;
    }

    static readonly Lazy<MemoryRecModel> Rec = new(() => new MemoryRecModel(ModelDir("eslav_rec", "eslav_PP-OCRv5_mobile_rec_infer.tar")));
    static readonly Lazy<FullOcrModel> NormalModel = new(() => new FullOcrModel(LocalDetectionModel.ChineseV5, Rec.Value));
    static readonly Lazy<FullOcrModel> AccurateModel = new(() =>
        new FullOcrModel(new MemoryDetModel(ModelDir("server_det", "PP-OCRv5_server_det_infer.tar")), Rec.Value));

    // Движок тяжёлый: держим несколько экземпляров и раздаём им фото по очереди.
    // Сначала ускоренный режим MKLDNN; если он падает на этом процессоре — обычный режим CPU.
    static QueuedPaddleOcrAll Create(Action<PaddleConfig> device, bool accurate) =>
        new(() => new PaddleOcrAll(accurate ? AccurateModel.Value : NormalModel.Value, device)
        {
            AllowRotateDetection = true,
            Enable180Classification = false,
            Detector = { MaxSize = accurate ? 2560 : 1600 }
        }, consumerCount: accurate ? Math.Clamp(Environment.ProcessorCount / 6, 1, 2) : Math.Clamp(Environment.ProcessorCount / 4, 1, 3));

    static readonly object Gate = new();
    static readonly QueuedPaddleOcrAll?[] engines = new QueuedPaddleOcrAll?[2];
    static bool fallback;

    static QueuedPaddleOcrAll Engine(bool accurate)
    {
        lock (Gate)
        {
            int i = accurate ? 1 : 0;
            return engines[i] ??= Create(fallback ? PaddleDevice.Blas() : PaddleDevice.Mkldnn(), accurate);
        }
    }

    static async Task<PaddleOcrResult> RunOcr(Mat src, bool accurate)
    {
        for (int attempt = 0; ; attempt++)
        {
            var e = Engine(accurate);
            try { return await e.Run(src); }
            catch (Exception) when (attempt < 2)
            {
                lock (Gate)
                {
                    // первый сбой — переключаемся с MKLDNN на обычный режим CPU; дальше просто повторяем
                    if (!fallback)
                    {
                        fallback = true;
                        for (int i = 0; i < engines.Length; i++)
                        {
                            try { engines[i]?.Dispose(); } catch { }
                            engines[i] = null;
                        }
                    }
                }
                await Task.Delay(300);
            }
        }
    }

    // Строки PaddleOCR разбиваются на слова с примерными координатами (пропорционально числу символов),
    // чтобы разбор ценников работал с положением слов.
    public static async Task<List<W>> ReadWords(string path)
    {
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        if (src.Empty()) throw new Exception("Не удалось открыть изображение");
        return await ReadWords(src, false);
    }

    public static async Task<List<W>> ReadWords(Mat src, bool accurate)
    {
        var res = await RunOcr(src, accurate);
        var words = new List<W>();
        foreach (var r in res.Regions)
        {
            var text = (r.Text ?? "").Trim();
            if (text.Length == 0) continue;
            var br = r.Rect.BoundingRect();
            double l = br.Left, t = br.Top, rt = br.Right, b = br.Bottom, w = rt - l, h = b - t;
            if (h > w * 1.3) { words.Add(new W(Txt.Fix(text), l, t, rt, b)); continue; } // вертикальный текст
            int idx = 0;
            foreach (var part in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                int s = text.IndexOf(part, idx, StringComparison.Ordinal);
                if (s < 0) s = idx;
                int e = s + part.Length;
                idx = e;
                words.Add(new W(Txt.Fix(part), l + w * s / text.Length, t, l + w * e / text.Length, b));
            }
        }
        return words;
    }

    // «Мусорное» название: слишком длинное (слились соседние ценники), склейка «Ед.:», кусок шапки.
    static bool Garbled(string n) =>
        n.Length > 60 || Regex.IsMatch(n, @"Ед\.?:|аркет|ротек\s*М|""|СВООО", RegexOptions.IgnoreCase);

    // Проблемное фото: ценник не найден, нет цены или названия, сеть не определена, мусорные названия.
    static bool IsProblem(string key, List<Row> rows) =>
        key.Length == 0 || rows.Count == 0 ||
        rows.Any(r => r.Price == null || string.IsNullOrWhiteSpace(r.Name) || r.Name == "НЕ НАЙДЕНО" || Garbled(r.Name));

    // Качество результата прохода: полный ценник +3, только цена +1, лишний частичный −1, мусор в названии −1.
    static int Quality(List<Row> rows) =>
        rows.Sum(r =>
        {
            bool name = !string.IsNullOrWhiteSpace(r.Name) && r.Name != "НЕ НАЙДЕНО";
            int q = r.Price != null && name ? 3 : r.Price != null ? 1 : -1;
            if (name && Garbled(r.Name)) q -= 1;
            return q;
        });

    async static Task<(string Key, List<Row> Rows)> Pass(Mat src, string path, string file, List<QrBox> codes, bool accurate, string? forced)
    {
        var words = await ReadWords(src, accurate);
        var (key, rows) = forced != null ? Parsers.Forced(forced, words, codes, file) : Parsers.Auto(words, codes, file);
        if (key == "agrotek") rows = await RefineTags(src, rows, file, accurate);
        return (key, rows);
    }

    // forced — сеть известна заранее (фото из папки этой сети): определение сети пропускается.
    public static async Task<List<TagRow>> Recognize(string path, string? forced = null)
    {
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        if (src.Empty()) throw new Exception("Не удалось открыть изображение");
        var file = Path.GetFileName(path);
        var codes = await Task.Run(() => Qr.Find(path));

        var (key, rows) = Mode == OcrMode.AccurateAll
            ? await Pass(src, path, file, codes, true, forced)
            : await Pass(src, path, file, codes, false, forced);
        if (Mode == OcrMode.AccurateForProblems && IsProblem(key, rows))
        {
            try
            {
                var acc = await Pass(src, path, file, codes, true, forced);
                if (Quality(acc.Rows) > Quality(rows) || (key.Length == 0 && acc.Key.Length > 0)) (key, rows) = acc;
            }
            catch { /* точный проход не удался — остаётся обычный результат */ }
        }
        rows = AttachEan(rows, codes);
        return rows.Select(r => new TagRow(key, r with { FullPath = path })).ToList();
    }

    // Штрихкод EAN к ценнику: прочитанный с картинки (ZXing) внутри рамки ценника,
    // иначе 13 цифр из текста ценника с верной контрольной цифрой. Нет штрихкода — ничего не меняется.
    static List<Row> AttachEan(List<Row> rows, List<QrBox> codes)
    {
        var lin = codes.Where(c => c.Linear && Ean.Valid(c.Text)).ToList();
        return rows.Select(r =>
        {
            string ean = "";
            if (r.Box != null && lin.Count > 0)
            {
                double w = r.Box.R - r.Box.L, h = r.Box.B - r.Box.T;
                var hit = lin.Where(c => c.Cx > r.Box.L - w * 0.3 && c.Cx < r.Box.R + w * 0.3
                                         && c.Cy > r.Box.T - h * 0.3 && c.Cy < r.Box.B + h * 0.6)
                             .OrderBy(c => Math.Abs(c.Cx - (r.Box.L + r.Box.R) / 2) + Math.Abs(c.Cy - (r.Box.T + r.Box.B) / 2))
                             .FirstOrDefault();
                if (hit != null) ean = hit.Text;
            }
            if (ean.Length == 0 && Ean.Valid(r.Code)) ean = r.Code;
            return ean.Length > 0 ? r with { Ean = ean } : r;
        }).ToList();
    }

    // Ценник вырезается, увеличивается и распознаётся заново.
    // Обычный режим — только мелкие (высота «Цена» < 40 px); точный режим — все.
    static async Task<List<Row>> RefineTags(Mat src, List<Row> rows, string file, bool accurate)
    {
        var res = new List<Row>();
        foreach (var r in rows)
        {
            if (r.Box == null || r.AnchorH <= 0 || (!accurate && r.AnchorH >= 40)) { res.Add(r); continue; }
            double H = r.AnchorH, k = Math.Clamp(56.0 / H, 1.0, 3.0);
            if (accurate) k = Math.Max(k, 1.5);
            int x0 = (int)Math.Max(0, r.Box.L - H * 0.6), y0 = (int)Math.Max(0, r.Box.T - H * 1.2);
            int x1 = (int)Math.Min(src.Width, r.Box.R + H * 0.6), y1 = (int)Math.Min(src.Height, r.Box.B + H * 0.6);
            if (x1 - x0 < 20 || y1 - y0 < 20) { res.Add(r); continue; }
            try
            {
                using var roi = new Mat(src, new Rect(x0, y0, x1 - x0, y1 - y0));
                using var big = roi.Resize(new OpenCvSharp.Size(0, 0), k, k, InterpolationFlags.Cubic);
                var cw = await ReadWords(big, accurate);
                var cr = Parsers.Agrotek(cw, file);
                // из вырезки берём ценник, чья «Цена» там же, где у исходного
                double ex = (r.Box.L - x0) * k, ey = (r.Box.B - y0) * k;
                var best = cr.Where(c => c.Box != null)
                             .OrderBy(c => Math.Pow(c.Box!.L - ex, 2) + Math.Pow(c.Box.B - ey, 2)).FirstOrDefault();
                if (best != null && best.Name.Length >= r.Name.Length * 0.7)
                    res.Add(r with { Name = best.Name, Price = r.Price ?? best.Price, Code = best.Code.Length > 0 ? best.Code : r.Code,
                                     Assort = r.Assort || best.Assort });
                else res.Add(r);
            }
            catch { res.Add(r); }
        }
        return res;
    }
}

static class Ean
{
    // Контрольная цифра EAN-13 / EAN-8.
    public static bool Valid(string? s)
    {
        if (string.IsNullOrEmpty(s) || (s.Length != 13 && s.Length != 8) || !s.All(char.IsDigit)) return false;
        int sum = 0;
        for (int i = 0; i < s.Length - 1; i++)
        {
            int d = s[i] - '0';
            bool x3 = s.Length == 13 ? i % 2 == 1 : i % 2 == 0;
            sum += x3 ? d * 3 : d;
        }
        return (10 - sum % 10) % 10 == s[^1] - '0';
    }
}

// Разбор ценников по сетям. Правила цены: две цены (со скидкой / без) — пишем со скидкой;
// старая / новая — новую; у Оптовика — розничную.
static class Parsers
{
    static readonly Regex Code6 = new(@"^\d{6}$", RegexOptions.Compiled);
    static readonly Regex NumRx = new(@"^\d{1,6}$", RegexOptions.Compiled);
    static readonly Regex BigRx = new(@"^\d{2,6}([.,]\d{2})?$", RegexOptions.Compiled);
    static readonly Regex KopRx = new(@"^[.,]?\d{2}$", RegexOptions.Compiled);
    static readonly Regex NoiseRx = new(@"^[\d/|\\.,:;_\-]+$", RegexOptions.Compiled);
    static readonly Regex LettersRx = new(@"\p{L}{2,}", RegexOptions.Compiled);
    static readonly Regex DateRx = new(@"^\d{1,2}[.,]\d{1,2}[.,]\d{2,4}$", RegexOptions.Compiled);
    static readonly Regex Ean13 = new(@"^\d{13}$", RegexOptions.Compiled);
    static readonly HashSet<string> Skip = new(StringComparer.OrdinalIgnoreCase)
        { "шт", "шт.", "р", "р.", "₽", "руб", "руб.", "Россия", "1", "00" };

    static bool Lc(W x, params string[] parts)
    {
        var t = x.Text.ToLowerInvariant();
        return parts.Any(s => t.Contains(s));
    }

    static bool Has(List<W> words, params string[] parts) => words.Any(x => Lc(x, parts));

    static List<Row> OrNotFound(List<Row> r, string file) =>
        r.Count > 0 ? r : new List<Row> { new Row(file, "НЕ НАЙДЕНО", null, "") };

    static decimal? Dec(string s) =>
        decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out var v) ? v : null;

    static List<List<W>> Lines(IEnumerable<W> ws)
    {
        var lines = new List<List<W>>();
        foreach (var wd in ws.OrderBy(x => x.Cy))
        {
            var last = lines.LastOrDefault();
            if (last != null && Math.Abs(wd.Cy - last.Average(x => x.Cy)) < wd.H * 0.6) last.Add(wd);
            else lines.Add(new List<W> { wd });
        }
        foreach (var l in lines) l.Sort((x, y) => x.Left.CompareTo(y.Left));
        return lines;
    }

    static string JoinLines(IEnumerable<W> ws)
    {
        var s = string.Join(" ", Lines(ws).Select(l => string.Join(" ", l.Select(x => x.Text))));
        return Regex.Replace(s, @"\s+", " ").Trim();
    }

    // Название товара: строки -> только осмысленные токены.
    static string Name(IEnumerable<W> ws)
    {
        // слипшиеся слова «ДобрыйМанго» -> «Добрый Манго»
        var s = string.Join(" ", Lines(ws).Select(l => string.Join(" ",
            l.SelectMany(x => Regex.Split(x.Text, @"(?<=[а-яё])(?=[А-ЯЁ][а-яё])")).Where(Txt.Keep))));
        return Regex.Replace(s, @"\s+", " ").Trim();
    }

    // Целая часть + копейки: копейки — мелкие 2 цифры справа сверху (или уже в самом числе: 119.99).
    // Если копейки не найдены отдельно, а число длинное (11999), копейки приклеились — отделяем.
    static decimal? MakePrice(W integer, IEnumerable<W> words, double xMax, bool kopAlways)
    {
        var txt = integer.Text.Replace(',', '.');
        var m = Regex.Match(txt, @"^(\d+)\.(\d{2})$");
        if (m.Success) return Dec(m.Groups[1].Value + "." + m.Groups[2].Value);
        var digits = Regex.Replace(txt, @"\D", "");
        if (digits.Length == 0) return null;
        var kop = words.Where(x => x != integer && KopRx.IsMatch(x.Text)
                                   && x.Left >= integer.Right - integer.H * 0.4
                                   && x.Left - integer.Right < integer.H * 2.2
                                   && x.Cy < integer.Cy && x.H < integer.H * 0.85 && x.Right <= xMax)
                       .OrderBy(x => x.Left).FirstOrDefault();
        if (kop != null) return Dec(digits + "." + Regex.Replace(kop.Text, @"\D", ""));
        if (kopAlways && digits.Length >= 5) return Dec(digits[..^2] + "." + digits[^2..]);
        return Dec(digits);
    }

    // Цена из строки «Цена: 399.00 руб.» (Агротек): берётся только число сразу после «Цена:».
    // Без точки: 39900 -> 399.00, 6250 -> 62.50.
    static readonly Regex MoneyRx = new(@"^\d{1,5}[.,][\dоОoO]{2}$", RegexOptions.Compiled);

    // слова той же строки справа от w (строго по высоте, без соседних строк)
    static IEnumerable<W> RightOnLine(W w, List<W> words) =>
        words.Where(x => x != w && Math.Abs(x.Cy - w.Cy) < w.H * 0.3 && x.H < w.H * 1.6 && x.Left >= w.Right - w.H * 0.5)
             .OrderBy(x => x.Left);

    static decimal? LinePrice(W p, List<W> words)
    {
        double H = p.H;
        // 1) число вида 228.00 справа от «Цена» (допускается наклон ценника — чуть ниже/выше)
        var money = words.Where(x => x != p && MoneyRx.IsMatch(x.Text) && x.Left >= p.Left + H * 0.5 && x.Left < p.Right + H * 8
                                     && x.Cy > p.Top - H * 0.6 && x.Cy < p.Bottom + H * 1.5)
                         .OrderBy(x => Math.Abs(x.Cy - p.Cy) * 2 + Math.Max(0, x.Left - p.Right))
                         .FirstOrDefault();
        if (money != null)
        {
            var mt = money.Text.Replace(',', '.').Replace('о', '0').Replace('О', '0').Replace('o', '0').Replace('O', '0');
            return Dec(mt);
        }

        // 2) разбор строки «Цена: 39900 руб.» (точка не прочиталась)
        var sb = new System.Text.StringBuilder();
        double prevR = p.Right;
        sb.Append(p.Text).Append(' ');
        foreach (var x in RightOnLine(p, words))
        {
            if (x.Left - prevR > p.H * 2.5) break;
            sb.Append(x.Text).Append(' ');
            prevR = x.Right;
        }
        var s = sb.ToString();
        int i = s.IndexOf("ена", StringComparison.OrdinalIgnoreCase);
        s = i >= 0 ? s[(i + 3)..] : (s.Contains(':') ? s[(s.IndexOf(':') + 1)..] : s);

        var num = new System.Text.StringBuilder();
        bool started = false;
        foreach (var c in s)
        {
            if (char.IsDigit(c)) { num.Append(c); started = true; }
            else if (!started) continue;
            else if (c is '.' or ',') num.Append('.');
            else if (c is 'о' or 'О' or 'o' or 'O') num.Append('0');
            else if (c == ' ') continue;
            else break;
        }
        var t = num.ToString().TrimEnd('.');
        var m = Regex.Match(t, @"^(\d+)\.(\d{1,2})");
        if (m.Success) return Dec(m.Groups[1].Value + "." + m.Groups[2].Value.PadRight(2, '0'));
        t = t.Replace(".", "");
        if (t.Length == 0 || t.Length > 6) return null;
        return t.Length >= 4 ? Dec(t[..^2] + "." + t[^2..]) : Dec(t);
    }

    // ---------- Рукописный ценник «АКЦИЯ!»: берём НОВУЮ цену ----------
    public static List<Row> Promo(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var n in words.Where(x => x.Text.StartsWith("НОВАЯ", StringComparison.OrdinalIgnoreCase)))
        {
            var c = words.FirstOrDefault(x => x.Text.StartsWith("ЦЕН", StringComparison.OrdinalIgnoreCase)
                                              && Math.Abs(x.Left - n.Left) < n.H * 2
                                              && x.Top > n.Top && x.Top < n.Bottom + n.H * 2);
            if (c == null) continue;
            double midY = (n.Cy + c.Cy) / 2;
            var rub = words.Where(x => x.Text.TrimStart('.').StartsWith("РУБ", StringComparison.OrdinalIgnoreCase)
                                       && Math.Abs(x.Cy - midY) < n.H * 2.5 && x.Left > n.Right)
                           .OrderBy(x => x.Left).FirstOrDefault();
            double xr = rub != null ? rub.Left : n.Left + n.H * 14;

            var digits = words.Where(x => Regex.IsMatch(x.Text, @"^\d{1,5}$") && x.Left >= n.Right - 2
                                          && x.Right <= xr + 2 && Math.Abs(x.Cy - midY) < n.H * 1.6)
                              .OrderBy(x => x.Left).ToList();
            decimal? price = null;
            if (digits.Count > 0 && decimal.TryParse(string.Concat(digits.Select(x => x.Text)), out var v)) price = v;

            var old = words.FirstOrDefault(x => x.Text.StartsWith("СТАРАЯ", StringComparison.OrdinalIgnoreCase)
                                                && Math.Abs(x.Left - n.Left) < n.H * 2 && x.Cy < n.Cy);
            double bottom = old != null ? old.Top : n.Top - n.H * 3;
            var head = words.FirstOrDefault(x => x.Text.StartsWith("АКЦИЯ", StringComparison.OrdinalIgnoreCase) && x.Cy < bottom);
            double top = head != null ? head.Bottom : bottom - n.H * 8;
            var name = JoinLines(words.Where(x => x.Cy > top && x.Cy < bottom && x.Cx >= n.Left - n.H * 2
                                                  && x.Cx <= xr + n.H && LettersRx.IsMatch(x.Text)));
            rows.Add(new Row(file, name, price, "", new Bx(n.Left - n.H * 2, top - n.H, xr + n.H * 2, c.Bottom + n.H)));
        }
        return rows;
    }

    // ---------- Определение сети по признакам ----------
    //  Агротек  — шапка ООО "Агротек Маркет - СВ" (а также «Производитель:» и «PLU»)
    //  Оптовик  — две цены: РОЗНИЧНАЯ и ОПТОВАЯ (пишем розничную)
    //  Юкидим   — шапка "Макеров А.В. ИП"
    //  КБ       — QR слева ВНИЗУ, под ценой
    //  Бристоль — QR слева ВВЕРХУ, над ценой
    //  если QR не найден: название над ценой -> КБ, под ценой -> Бристоль
    static readonly Regex AssortRx = new(@"\bв\s*а[сc]{1,2}[\s.\-]*т[еe]\b|\bа[сc]{2}[\s.\-]*т[еe]\b|ассорт|ас-те|асс-те",
                                         RegexOptions.Compiled | RegexOptions.IgnoreCase);
    static readonly Regex CardRx = new(@"^(карт[еыуa]|картой|kapt[eo])[:.,]?$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static bool IsAssort(string s) => AssortRx.IsMatch(s ?? "");

    // Сеть задана папкой: разбор её парсером (рукописная «АКЦИЯ» тоже получает эту сеть).
    // Ключ — короткое имя известной сети (agrotek…), иначе заголовок столбца Лист2 — его парсер выбирается автоматически.
    public static (string Key, List<Row> Rows) Forced(string key, List<W> words, List<QrBox> codes, string file)
    {
        var promo = Promo(words, file);
        var rows = promo.Count > 0 ? promo : key switch
        {
            "agrotek" => OrNotFound(Agrotek(words, file), file),
            "optovik" => OrNotFound(Optovik(words, file), file),
            "yukidim" => OrNotFound(Yukidim(words, file), file),
            "krasnoe" => OrNotFound(Kb(words, file), file),
            "bristol" => OrNotFound(Bristol(words, file), file),
            _ => AutoCore(words, codes.Where(c => !c.Linear).ToList(), file).Rows
        };
        return (key, Flags(words, rows));
    }

    static List<Row> Flags(List<W> words, List<Row> rows)
    {
        bool card = words.Any(x => CardRx.IsMatch(x.Text)) || Regex.IsMatch(JoinLines(words), @"по\s*карт[еоы]|без\s*карт[ыи]|\bкартой\b", RegexOptions.IgnoreCase);
        return rows.Select(r => r with { Assort = r.Assort || IsAssort(r.Name), Card = card }).ToList();
    }

    public static (string Key, List<Row> Rows) Auto(List<W> words, List<QrBox> codes, string file)
    {
        var (key, rows) = AutoCore(words, codes.Where(c => !c.Linear).ToList(), file);
        bool card = words.Any(x => CardRx.IsMatch(x.Text)) || Regex.IsMatch(JoinLines(words), @"по\s*карт[еоы]|без\s*карт[ыи]|\bкартой\b", RegexOptions.IgnoreCase);
        return (key, rows.Select(r => r with { Assort = r.Assort || IsAssort(r.Name), Card = card }).ToList());
    }

    static (string Key, List<Row> Rows) AutoCore(List<W> words, List<QrBox> qrs, string file)
    {
        var promo = Promo(words, file);
        if (promo.Count > 0) return ("", promo);

        if (Has(words, "аркет", "маркет", "mapkem", "apkem", "pomek", "ромек", "гротек", "роизвод", "оизводит"))
            return ("agrotek", OrNotFound(Agrotek(words, file), file));

        if (Has(words, "озничн", "зничная") || Has(words, "оптова", "птовая"))
            return ("optovik", OrNotFound(Optovik(words, file), file));

        if (Has(words, "макеров", "акеров", "керов"))
            return ("yukidim", OrNotFound(Yukidim(words, file), file));

        var big = BigNumbers(words);
        if (big.Count > 0)
        {
            var pr = big[0];
            // QR, относящийся к этому ценнику: левее/под ценой (КБ) или левее/над ценой (Бристоль)
            bool NearX(QrBox q) => q.Cx >= pr.Left - 4.0 * pr.H && q.Cx <= pr.Right + 0.5 * pr.H;
            bool below = qrs.Any(q => NearX(q) && q.Cy > pr.Bottom - 0.2 * pr.H && q.Cy < pr.Bottom + 2.5 * pr.H);
            bool above = qrs.Any(q => NearX(q) && q.Cy < pr.Top + 0.2 * pr.H && q.Cy > pr.Top - 2.5 * pr.H);
            if (below && !above) return ("krasnoe", OrNotFound(Kb(words, file), file));
            if (above && !below) return ("bristol", OrNotFound(Bristol(words, file), file));

            // запасной признак: где название относительно цены; «без акции» есть только у Бристоля
            if (Has(words, "акции", "без ак")) return ("bristol", OrNotFound(Bristol(words, file), file));
            bool InX(W x) => x.Cx >= pr.Left - 2.5 * pr.H && x.Cx <= pr.Right + 2.2 * pr.H
                             && LettersRx.IsMatch(x.Text) && !Skip.Contains(x.Text);
            int nAbove = words.Count(x => InX(x) && x.Cy < pr.Top && x.Cy > pr.Top - 3.0 * pr.H);
            int nBelow = words.Count(x => InX(x) && x.Cy > pr.Bottom && x.Cy < pr.Bottom + 2.8 * pr.H);
            if (nAbove > nBelow) return ("krasnoe", OrNotFound(Kb(words, file), file));
            if (nBelow > nAbove) return ("bristol", OrNotFound(Bristol(words, file), file));
        }
        return ("", new List<Row> { new Row(file, "НЕ НАЙДЕНО", null, "") });
    }

    static readonly Regex StopRx = new(@"ена[:.]|роизвод|оизводит|^plu|^рlu|руб|^\d{1,2}[.,]\d{2}[.,]\d{2,4}$",
                                       RegexOptions.Compiled | RegexOptions.IgnoreCase);
    static readonly Regex EdRx = new(@"^(ед|еа|е1|е2|ea|e1|e2|дд)\S{0,4}$|^(ед|еа)\.|^(шт|ш|кг)\.?$|^\d?[тшm]т$",
                                     RegexOptions.Compiled | RegexOptions.IgnoreCase);

    // ---------- Агротек: шапка ООО «Агротек Маркет - СВ», «Ед.: 1 шт  код», название, «Цена: 399.00 руб.» ----------
    public static List<Row> Agrotek(List<W> words, string file)
    {
        var rows = new List<Row>();
        var prices = words.Where(x => Regex.IsMatch(x.Text, @"^[ЦUПДц]?[еe][нH][аa][:.]?$|^[ЦUПДц][еe][нH][аa]", RegexOptions.IgnoreCase)
                                      && !Lc(x, "роизв"))
                          .OrderBy(x => x.Top).ToList();
        foreach (var p in prices)
        {
            double H = p.H;
            // ширина ценника ≈ 1.45 × ширина строки «Цена: 399.00 руб.»
            double lineR = p.Right;
            foreach (var x in RightOnLine(p, words))
            {
                if (x.Left - lineR > H * 2.5) break;
                lineR = x.Right;
            }
            double wTag = Math.Max((lineR - p.Left) * 1.45, H * 6);
            double xl = p.Left - H * 0.8, xr = p.Left + wTag;

            // шапка этого ценника — ближайшая над «Цена», начинается у левого края ценника;
            // в том же ряду предпочитается полная («...Маркет...»), а не обрывок «ООО» соседнего ценника
            var hds = words.Where(x => Txt.IsHeaderText(x.Text) && x.Cy < p.Top && x.Top > p.Top - H * 10
                                       && x.Right > xl && x.Left < p.Left + wTag * 0.6).ToList();
            W? hdr = null;
            if (hds.Count > 0)
            {
                var near = hds.OrderByDescending(x => x.Top).First();
                hdr = hds.Where(x => Txt.IsFullHeader(x.Text) && Math.Abs(x.Cy - near.Cy) < H * 1.5)
                         .OrderByDescending(x => x.Top).FirstOrDefault() ?? near;
            }
            double top = p.Top - H * 7;
            if (hdr != null)
            {
                var hl = words.Where(x => Math.Abs(x.Cy - hdr.Cy) < hdr.H * 0.6 && x.Cx > xl - H * 2 && x.Cx < xr + H * 2).ToList();
                if (hl.Count == 0) hl.Add(hdr);
                xl = Math.Max(Math.Min(xl, hl.Min(x => x.Left) - H * 0.5), p.Left - H * 2);
                xr = Math.Min(Math.Max(xr, hl.Max(x => x.Right) + H * 0.5), p.Left + wTag * 1.3);
                top = hdr.Cy + hdr.H * 0.2; // у наклонного ценника рамка шапки высокая — берём от её середины
            }
            // без шапки: не залезать на ценник выше (его «Цена», «Производитель», дата)
            var stop = words.Where(x => x != p && x.Cx >= xl && x.Cx <= xr && x.Bottom < p.Top && x.Top > top
                                        && StopRx.IsMatch(x.Text))
                            .OrderByDescending(x => x.Bottom).FirstOrDefault();
            if (stop != null) top = Math.Max(top, stop.Bottom);

            var area = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy > top && x.Cy < p.Top - H * 0.2
                                        && !Txt.IsHeaderText(x.Text)).ToList();
            var code = area.Where(x => Code6.IsMatch(x.Text)).OrderBy(x => x.Top).FirstOrDefault();

            // строка «Ед.: 1 шт  код» набрана мельче названия и стоит над ним: отбрасываем мелкие слова над названием
            var big = area.Where(x => Txt.Keep(x.Text) && Regex.IsMatch(x.Text, @"[^\W\d_]{3,}")).ToList();
            if (big.Count > 0)
            {
                double nameH = big.Max(x => x.H);
                var nameTop = big.Where(x => x.H >= nameH * 0.75).Min(x => x.Cy);
                area = area.Where(x => !(x.H < nameH * 0.75 && x.Cy < nameTop - x.H * 0.4) && !EdRx.IsMatch(x.Text)).ToList();
            }
            var name = Name(area);
            rows.Add(new Row(file, name, LinePrice(p, words), code?.Text ?? "",
                             new Bx(xl, top - H * 0.3, xr, p.Bottom + H * 0.4), null, H, IsAssort(JoinLines(area))));
        }
        return rows;
    }

    // ---------- Оптовик: название сверху, РОЗНИЧНАЯ / ОПТОВАЯ, берём розничную ----------
    public static List<Row> Optovik(List<W> words, string file)
    {
        var rows = new List<Row>();
        var anchors = words.Where(x => Lc(x, "озничн", "зничная")).ToList();
        if (anchors.Count == 0)
        {
            // «РОЗНИЧНАЯ» не прочиталась: розничная цена — левее «ОПТОВАЯ»
            foreach (var o in words.Where(x => Lc(x, "оптова", "птовая")))
                anchors.Add(new W("РОЗНИЧНАЯ", o.Left - (o.Right - o.Left) * 1.3, o.Top, o.Left - (o.Right - o.Left) * 0.2, o.Bottom));
        }
        foreach (var a in anchors)
        {
            var o = words.Where(x => Lc(x, "оптова", "птовая") && Math.Abs(x.Cy - a.Cy) < a.H && x.Left > a.Right)
                         .OrderBy(x => x.Left).FirstOrDefault();
            double xl = a.Left - a.H * 1.5;
            double split = o != null ? o.Left - a.H * 0.5 : a.Left + a.H * 12;
            double xr = o != null ? o.Right + (o.Left - a.Left) * 0.6 : a.Left + a.H * 24;

            var integer = words.Where(x => Regex.IsMatch(x.Text, @"^\d{2,5}[₽РрPp]?$") && x.Cx >= xl && x.Cx < split
                                           && x.Top > a.Bottom - 2 && x.Top < a.Bottom + a.H * 6)
                               .OrderByDescending(x => x.H).FirstOrDefault();
            if (integer != null) integer = integer with { Text = Regex.Replace(integer.Text, @"\D", "") };
            decimal? price = integer != null ? MakePrice(integer, words, split + a.H, false) : null;

            // код товара (4–6 цифр) — справа в первой строке ценника; название — от неё до «РОЗНИЧНАЯ»
            var code = words.Where(x => Regex.IsMatch(x.Text, @"^\d{4,6}$") && x.Cx > split && x.Cx < xr
                                        && x.Cy < a.Top && x.Cy > a.Cy - a.H * 7)
                            .OrderBy(x => x.Cy).FirstOrDefault();
            double nameTop = code != null ? code.Top - a.H * 0.5 : a.Cy - a.H * 4;
            var nameWords = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy < a.Top && x.Cy > nameTop && x != code
                                             && !NoiseRx.IsMatch(x.Text) && !Skip.Contains(x.Text)
                                             && !Regex.IsMatch(x.Text, @"^\d+/\d+") && !Regex.IsMatch(x.Text, @"^[|\\/Il1]+$"));
            bool assort = IsAssort(JoinLines(nameWords));
            var name = Name(nameWords);
            name = Regex.Replace(name, @"\bв\s+а[сc]+\s*-?\s*т[еe]\b|\bа[сc]+-?т[еe]\b", "", RegexOptions.IgnoreCase);
            name = Regex.Replace(name, @"\s+", " ").Trim();
            rows.Add(new Row(file, name, price, code?.Text ?? "",
                             new Bx(xl, nameTop - a.H, xr, a.Bottom + a.H * 6), null, 0, assort));
        }
        return rows;
    }

    // ---------- Юкидим: шапка «Макеров А.В. ИП | дата», название, крупная цена ----------
    public static List<Row> Yukidim(List<W> words, string file)
    {
        var rows = new List<Row>();
        var anchors = words.Where(x => Lc(x, "макеров", "акеров", "керов")).ToList();
        foreach (var m in anchors)
        {
            double H = m.H;
            var date = words.Where(x => DateRx.IsMatch(x.Text) && Math.Abs(x.Cy - m.Cy) < H && x.Left > m.Right)
                            .OrderBy(x => x.Left).FirstOrDefault();
            var nextHdr = anchors.Where(x => x != m && Math.Abs(x.Cy - m.Cy) < H * 2 && x.Left > m.Right)
                                 .OrderBy(x => x.Left).FirstOrDefault();
            double xl = m.Left - H * 2.5;
            double xr = date != null ? date.Right + H * 3.5 : m.Left + H * 22;
            if (nextHdr != null) xr = Math.Min(xr, nextHdr.Left - H * 1.5);

            var body = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy > m.Cy + H * 0.8 && x.Cy < m.Cy + H * 18).ToList();
            var integer = body.Where(x => NumRx.IsMatch(x.Text) && x.Text.Length <= 5 && x.H >= H * 1.3)
                              .OrderByDescending(x => x.H).FirstOrDefault();
            decimal? price = integer != null ? MakePrice(integer, body, xr, false) : null;
            double limit = integer != null ? integer.Top + integer.H * 0.3 : m.Cy + H * 7;
            var name = Name(body.Where(x => x.Cy < limit && !NoiseRx.IsMatch(x.Text) && !Skip.Contains(x.Text)
                                            && !Lc(x, "акеров", "керов")));
            var code = body.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code, new Bx(xl, m.Top - H, xr, m.Cy + H * 13)));
        }
        return rows;
    }

    // ---------- крупные числа-цены (КБ, Бристоль) ----------
    static List<W> BigNumbers(List<W> words)
    {
        var cands = words.Where(x => BigRx.IsMatch(x.Text)).OrderByDescending(x => x.H).ToList();
        var res = new List<W>();
        if (cands.Count == 0) return res;
        double max = cands[0].H;
        foreach (var c in cands)
        {
            if (c.H < max * 0.6) break;
            if (res.Any(p => Math.Abs(c.Cx - p.Cx) < p.H * 4 && Math.Abs(c.Cy - p.Cy) < p.H * 3)) continue;
            res.Add(c);
        }
        return res;
    }

    // ---------- Красное и Белое: название СВЕРХУ цены; старая цена мельче и зачёркнута ----------
    public static List<Row> Kb(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var p in BigNumbers(words))
        {
            var region = words.Where(x => x.Cx >= p.Left - 2.5 * p.H && x.Cx <= p.Right + 1.8 * p.H).ToList();
            var name = Name(region.Where(x => x.Cy < p.Top + p.H * 0.1 && x.Cy > p.Top - 3.0 * p.H
                                                   && (LettersRx.IsMatch(x.Text) || Regex.IsMatch(x.Text, @"^[\d,.%]+$"))
                                                   && !Skip.Contains(x.Text)));
            var price = MakePrice(p, words, p.Right + 2.0 * p.H, true);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code,
                             new Bx(p.Left - 2.6 * p.H, p.Top - 3.2 * p.H, p.Right + 2.0 * p.H, p.Bottom + 2.6 * p.H)));
        }
        return rows;
    }

    // ---------- Бристоль: название СНИЗУ цены; «без акции» — зачёркнутая старая цена слева ----------
    public static List<Row> Bristol(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var p in BigNumbers(words))
        {
            var region = words.Where(x => x.Cx >= p.Left - 3.2 * p.H && x.Cx <= p.Right + 2.2 * p.H).ToList();
            var name = Name(region.Where(x => x.Cy > p.Bottom - p.H * 0.1 && x.Cy < p.Bottom + p.H * 2.8
                                                   && (LettersRx.IsMatch(x.Text) || Regex.IsMatch(x.Text, @"^\d+[,.]?\d*[лЛlL]$"))
                                                   && !Skip.Contains(x.Text) && x.Right - x.Left >= x.H * 0.7));
            var price = MakePrice(p, words, p.Right + 2.2 * p.H, true);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code,
                             new Bx(p.Left - 3.4 * p.H, p.Top - 1.6 * p.H, p.Right + 2.4 * p.H, p.Bottom + 3.0 * p.H)));
        }
        return rows;
    }
}
