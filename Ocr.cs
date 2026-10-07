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

// Модель распознавания, загружаемая в память: нативный Paddle падает на путях с кириллицей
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

// Распознавание текста: PaddleOCR (PP-OCRv5, модель для русского языка), полностью офлайн.
static class Ocr
{
    // Модель распознавания для русского (официальная PP-OCRv5 eslav): кладётся в сборку в models\eslav_rec;
    // если её нет (запуск из исходников) — скачивается один раз в %APPDATA%\PriceTagOcr\models.
    const string RecUrl = "https://paddle-model-ecology.bj.bcebos.com/paddlex/official_inference_model/paddle3.0.0/eslav_PP-OCRv5_mobile_rec_infer.tar";
    static readonly string[] RecFiles = { "inference.json", "inference.pdiparams", "inference.yml" };

    static bool ModelReady(string dir) => RecFiles.All(f => File.Exists(Path.Combine(dir, f)));

    static string RecModelDir()
    {
        string bundled = Path.Combine(AppContext.BaseDirectory, "models", "eslav_rec");
        if (ModelReady(bundled)) return bundled;
        string cache = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                                    "PriceTagOcr", "models", "eslav_rec");
        if (ModelReady(cache)) return cache;
        try
        {
            Directory.CreateDirectory(cache);
            using var http = new HttpClient { Timeout = TimeSpan.FromMinutes(5) };
            using var stream = http.GetStreamAsync(RecUrl).GetAwaiter().GetResult();
            using var tar = new System.Formats.Tar.TarReader(stream);
            System.Formats.Tar.TarEntry? e;
            while ((e = tar.GetNextEntry()) != null)
            {
                var name = Path.GetFileName(e.Name);
                if (e.DataStream != null && RecFiles.Contains(name))
                    e.ExtractToFile(Path.Combine(cache, name), true);
            }
        }
        catch (Exception ex)
        {
            throw new Exception("Не удалось скачать модель распознавания: " + ex.Message +
                                ". Скачайте готовую сборку со страницы Releases — модель там уже есть.");
        }
        if (!ModelReady(cache)) throw new Exception("Модель распознавания скачана не полностью.");
        return cache;
    }

    // Движок тяжёлый: держим несколько экземпляров и раздаём им фото по очереди.
    // Детектор текста — встроенный (PP-OCRv5), распознавание — русская модель; классификатор поворота не нужен.
    // Сначала ускоренный режим MKLDNN; если он падает на этом процессоре — обычный режим CPU.
    static readonly Lazy<FullOcrModel> Model = new(() =>
        new FullOcrModel(LocalDetectionModel.ChineseV5, new MemoryRecModel(RecModelDir())));

    static QueuedPaddleOcrAll Create(Action<PaddleConfig> device) =>
        new(() => new PaddleOcrAll(Model.Value, device)
        {
            AllowRotateDetection = true,
            Enable180Classification = false,
            Detector = { MaxSize = 1600 } // мелкий текст ценника на большом фото: не ужимать сильно
        }, consumerCount: Math.Clamp(Environment.ProcessorCount / 4, 1, 3));

    static readonly object Gate = new();
    static QueuedPaddleOcrAll? engine;
    static bool fallback;

    static QueuedPaddleOcrAll Engine
    {
        get
        {
            lock (Gate) return engine ??= Create(PaddleDevice.Mkldnn());
        }
    }

    static async Task<PaddleOcrResult> RunOcr(Mat src)
    {
        var e = Engine;
        try { return await e.Run(src); }
        catch (Exception) when (!fallback)
        {
            lock (Gate)
            {
                if (!fallback)
                {
                    fallback = true;
                    engine = Create(PaddleDevice.Blas());
                    try { e.Dispose(); } catch { }
                }
            }
            return await Engine.Run(src);
        }
    }

    // Строки PaddleOCR разбиваются на слова с примерными координатами (пропорционально числу символов),
    // чтобы разбор ценников работал с положением слов.
    public static async Task<List<W>> ReadWords(string path)
    {
        using var src = Cv2.ImDecode(File.ReadAllBytes(path), ImreadModes.Color);
        if (src.Empty()) throw new Exception("Не удалось открыть изображение");
        var res = await RunOcr(src);
        var words = new List<W>();
        foreach (var r in res.Regions)
        {
            var text = (r.Text ?? "").Trim();
            if (text.Length == 0) continue;
            var br = r.Rect.BoundingRect();
            double l = br.Left, t = br.Top, rt = br.Right, b = br.Bottom, w = rt - l, h = b - t;
            if (h > w * 1.3) { words.Add(new W(text, l, t, rt, b)); continue; } // вертикальный текст
            int idx = 0;
            foreach (var part in text.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            {
                int s = text.IndexOf(part, idx, StringComparison.Ordinal);
                if (s < 0) s = idx;
                int e = s + part.Length;
                idx = e;
                words.Add(new W(part, l + w * s / text.Length, t, l + w * e / text.Length, b));
            }
        }
        return words;
    }

    public static async Task<List<TagRow>> Recognize(string path)
    {
        var words = await ReadWords(path);
        var qrs = await Task.Run(() => Qr.Find(path));
        var (key, rows) = Parsers.Auto(words, qrs, Path.GetFileName(path));
        return rows.Select(r => new TagRow(key, r)).ToList();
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

    static string JoinLines(IEnumerable<W> ws)
    {
        var lines = new List<List<W>>();
        foreach (var wd in ws.OrderBy(x => x.Cy))
        {
            var last = lines.LastOrDefault();
            if (last != null && Math.Abs(wd.Cy - last.Average(x => x.Cy)) < wd.H * 0.6) last.Add(wd);
            else lines.Add(new List<W> { wd });
        }
        var s = string.Join(" ", lines.Select(l => string.Join(" ", l.OrderBy(x => x.Left).Select(x => x.Text))));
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

    // Цена из строки «Цена: 399.00 руб.» (Агротек). Без точки: 39900 -> 399.00, 6250 -> 62.50.
    static decimal? LinePrice(W p, List<W> words, double xr)
    {
        var line = words.Where(x => Math.Abs(x.Cy - p.Cy) < p.H * 0.7 && x.Left >= p.Left - 2 && x.Left <= xr)
                        .OrderBy(x => x.Left).Select(x => x.Text);
        var s = string.Join(" ", line);
        int i = s.IndexOf("ена", StringComparison.OrdinalIgnoreCase);
        if (i >= 0) s = s[(i + 3)..];
        int j = s.IndexOf("руб", StringComparison.OrdinalIgnoreCase);
        if (j < 0) j = s.IndexOf("ру", StringComparison.OrdinalIgnoreCase);
        if (j > 0) s = s[..j];
        s = s.Replace(" ", "").Replace(',', '.').Replace('О', '0').Replace('о', '0').Replace('O', '0').Replace('o', '0');
        var m = Regex.Match(s, @"(\d+)\.(\d{2})");
        if (m.Success) return Dec(m.Groups[1].Value + "." + m.Groups[2].Value);
        m = Regex.Match(s, @"\d+");
        if (!m.Success) return null;
        var d = m.Value;
        return d.Length >= 4 ? Dec(d[..^2] + "." + d[^2..]) : Dec(d);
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
            rows.Add(new Row(file, name, price, ""));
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
    public static (string Key, List<Row> Rows) Auto(List<W> words, List<QrBox> qrs, string file)
    {
        var promo = Promo(words, file);
        if (promo.Count > 0) return ("", promo);

        if (Has(words, "гротек", "агрот", "маркет") ||
            (Has(words, "роизводит", "оизводител") && Has(words, "plu", "рlu", "ру:")))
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

    static bool IsHeader(W x) => Lc(x, "гротек", "агрот", "маркет", "ооо", "-св", "св\"", "св”");

    // ---------- Агротек: шапка, «Ед.: 1 шт  код», название, «Цена: 399.00 руб.» ----------
    public static List<Row> Agrotek(List<W> words, string file)
    {
        var rows = new List<Row>();
        var prices = words.Where(x => x.Text.StartsWith("Цена", StringComparison.OrdinalIgnoreCase)
                                      || x.Text.StartsWith("Цeна", StringComparison.OrdinalIgnoreCase))
                          .OrderBy(x => x.Top).ToList();
        foreach (var p in prices)
        {
            double H = p.H;
            // шапка этого ценника: ближайшая сверху над «Цена», по горизонтали в пределах ценника
            var hdr = words.Where(x => IsHeader(x) && x.Bottom < p.Top && x.Top > p.Top - H * 12
                                       && x.Right > p.Left - H && x.Left < p.Left + H * 18)
                           .OrderByDescending(x => x.Top).FirstOrDefault();
            double xl, xr;
            if (hdr != null)
            {
                var hl = words.Where(x => Math.Abs(x.Cy - hdr.Cy) < hdr.H * 0.6 && x.Right > p.Left - H * 2
                                          && x.Left < p.Left + H * 20).ToList();
                xl = Math.Min(hl.Min(x => x.Left), p.Left) - H * 0.5;
                xr = Math.Max(hl.Max(x => x.Right), p.Right + H * 6) + H * 0.5;
            }
            else { xl = p.Left - H; xr = p.Left + H * 20; }
            double top = hdr?.Bottom ?? p.Top - H * 7;

            var e = words.Where(x => x.Text.StartsWith("Ед", StringComparison.OrdinalIgnoreCase)
                                     && x.Cx >= xl && x.Cx <= xr && x.Cy < p.Top && x.Cy > top - H * 0.5)
                         .OrderByDescending(x => x.Top).FirstOrDefault();
            if (e != null) top = Math.Max(top, e.Top);
            var code = words.Where(x => Code6.IsMatch(x.Text) && x.Cx >= xl && x.Cx <= xr
                                        && x.Cy > top - H && x.Cy < p.Top)
                            .OrderBy(x => x.Top).FirstOrDefault();

            bool OnEdLine(W x) => e != null && Math.Abs(x.Cy - e.Cy) < e.H * 0.6
                                  && (x.Right <= (code?.Left ?? xr) || x == code) && x.Left < e.Left + e.H * 6;
            var nameWords = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy > top && x.Cy < p.Top - H * 0.2
                                             && x != code && !OnEdLine(x) && !IsHeader(x) && !Code6.IsMatch(x.Text));
            var name = JoinLines(nameWords);
            name = Regex.Replace(name, @"^(Ед\.?:?\s*)?1\s*(шт|кг)\.?\s*", "", RegexOptions.IgnoreCase).Trim();
            rows.Add(new Row(file, name, LinePrice(p, words, xr), code?.Text ?? ""));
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

            var integer = words.Where(x => NumRx.IsMatch(x.Text) && x.Cx >= xl && x.Cx < split
                                           && x.Top > a.Bottom - 2 && x.Top < a.Bottom + a.H * 6)
                               .OrderByDescending(x => x.H).FirstOrDefault();
            decimal? price = integer != null ? MakePrice(integer, words, split + a.H, false) : null;

            // код товара (4–6 цифр) — справа в первой строке ценника; название — от неё до «РОЗНИЧНАЯ»
            var code = words.Where(x => Regex.IsMatch(x.Text, @"^\d{4,6}$") && x.Cx > split && x.Cx < xr
                                        && x.Cy < a.Top && x.Cy > a.Cy - a.H * 7)
                            .OrderBy(x => x.Cy).FirstOrDefault();
            double nameTop = code != null ? code.Top - a.H * 0.5 : a.Cy - a.H * 4;
            var nameWords = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy < a.Top && x.Cy > nameTop && x != code
                                             && !NoiseRx.IsMatch(x.Text) && !Skip.Contains(x.Text)
                                             && !Regex.IsMatch(x.Text, @"^\d+/\d+") && !Regex.IsMatch(x.Text, @"^[|\\/Il1]+$"));
            var name = JoinLines(nameWords);
            name = Regex.Replace(name, @"\bв\s+ас+\s*-?\s*те\b", "", RegexOptions.IgnoreCase);
            name = Regex.Replace(name, @"\s+", " ").Trim();
            rows.Add(new Row(file, name, price, code?.Text ?? ""));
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
            var name = JoinLines(body.Where(x => x.Cy < limit && !NoiseRx.IsMatch(x.Text) && !Skip.Contains(x.Text)));
            var code = body.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code));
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
            var name = JoinLines(region.Where(x => x.Cy < p.Top + p.H * 0.1 && x.Cy > p.Top - 3.0 * p.H
                                                   && (LettersRx.IsMatch(x.Text) || Regex.IsMatch(x.Text, @"^[\d,.%]+$"))
                                                   && !Skip.Contains(x.Text)));
            var price = MakePrice(p, words, p.Right + 2.0 * p.H, true);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code));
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
            var name = JoinLines(region.Where(x => x.Cy > p.Bottom - p.H * 0.1 && x.Cy < p.Bottom + p.H * 2.8
                                                   && (LettersRx.IsMatch(x.Text) || Regex.IsMatch(x.Text, @"^\d+[,.]?\d*[лЛlL]$"))
                                                   && !Skip.Contains(x.Text) && x.Right - x.Left >= x.H * 0.7));
            var price = MakePrice(p, words, p.Right + 2.2 * p.H, true);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code));
        }
        return rows;
    }
}
