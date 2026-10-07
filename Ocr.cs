using System.Text.RegularExpressions;
using Windows.Globalization;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;

sealed record W(string Text, double Left, double Top, double Right, double Bottom)
{
    public double Cx => (Left + Right) / 2;
    public double Cy => (Top + Bottom) / 2;
    public double H => Bottom - Top;
}

record TagRow(string Key, Row Row);

static class Ocr
{
    public static async Task<List<W>> ReadWords(string path)
    {
        var engine = OcrEngine.TryCreateFromLanguage(new Language("ru"))
                     ?? OcrEngine.TryCreateFromUserProfileLanguages()
                     ?? throw new Exception("Нет языкового пакета OCR (русский)");

        var sf = await StorageFile.GetFileFromPathAsync(path);
        using var stream = await sf.OpenReadAsync();
        var dec = await BitmapDecoder.CreateAsync(stream);
        double k = Math.Min(2.0, (double)OcrEngine.MaxImageDimension / Math.Max(dec.PixelWidth, dec.PixelHeight));
        var tr = new BitmapTransform
        {
            ScaledWidth = (uint)(dec.PixelWidth * k),
            ScaledHeight = (uint)(dec.PixelHeight * k),
            InterpolationMode = BitmapInterpolationMode.Fant
        };
        using var bmp = await dec.GetSoftwareBitmapAsync(
            BitmapPixelFormat.Bgra8, BitmapAlphaMode.Premultiplied, tr,
            ExifOrientationMode.RespectExifOrientation, ColorManagementMode.DoNotColorManage);
        var res = await engine.RecognizeAsync(bmp);
        return res.Lines.SelectMany(l => l.Words)
            .Select(w => new W(w.Text, w.BoundingRect.Left / k, w.BoundingRect.Top / k,
                               (w.BoundingRect.Left + w.BoundingRect.Width) / k,
                               (w.BoundingRect.Top + w.BoundingRect.Height) / k))
            .ToList();
    }

    public static async Task<List<TagRow>> Recognize(string path)
    {
        var words = await ReadWords(path);
        var qrs = await Task.Run(() => Qr.Find(path));
        var (key, rows) = Parsers.Auto(words, qrs, Path.GetFileName(path));
        return rows.Select(r => new TagRow(key, r)).ToList();
    }
}

// Разбор ценников по сетям. Правило цены: если на ценнике старая и новая цена — берём новую (крупную);
// у Оптовика берём розничную.
static class Parsers
{
    static readonly Regex Code6 = new(@"^\d{6}$", RegexOptions.Compiled);
    static readonly Regex NumRx = new(@"^\d{1,5}$", RegexOptions.Compiled);
    static readonly Regex BigRx = new(@"^\d{2,5}$", RegexOptions.Compiled);
    static readonly Regex KopRx = new(@"^[.,]?\d{2}$", RegexOptions.Compiled);
    static readonly Regex NoiseRx = new(@"^[\d/|\\.,:;_\-]+$", RegexOptions.Compiled);
    static readonly Regex LettersRx = new(@"\p{L}{2,}", RegexOptions.Compiled);
    static readonly Regex DateRx = new(@"^\d{2}\.\d{2}\.\d{4}$", RegexOptions.Compiled);
    static readonly Regex Ean13 = new(@"^\d{13}$", RegexOptions.Compiled);
    static readonly HashSet<string> Skip = new(StringComparer.OrdinalIgnoreCase) { "шт", "шт.", "р", "₽", "руб", "руб.", "Россия" };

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

    // Целая часть + копейки (мелкие 2 цифры справа сверху от целой части).
    static decimal? MakePrice(W integer, IEnumerable<W> words, double xMax)
    {
        var digits = Regex.Replace(integer.Text, @"\D", "");
        if (!decimal.TryParse(digits, out var v)) return null;
        var kop = words.Where(x => x != integer && KopRx.IsMatch(x.Text)
                                   && x.Left >= integer.Right - integer.H * 0.3
                                   && x.Left - integer.Right < integer.H * 2.2
                                   && x.Cy < integer.Cy && x.H < integer.H * 0.85 && x.Right <= xMax)
                       .OrderBy(x => x.Left).FirstOrDefault();
        if (kop != null) v += decimal.Parse(Regex.Replace(kop.Text, @"\D", "")) / 100m;
        return v;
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

    // ---------- Автоопределение сети по виду ценника ----------
    // ---------- Определение сети по признакам ----------
    //  Агротек  — шапка ООО "Агротек Маркет - СВ"
    //  Оптовик  — две цены: РОЗНИЧНАЯ и ОПТОВАЯ (пишем розничную)
    //  Юкидим   — шапка "Макеров А.В. ИП"
    //  КБ       — QR слева ВНИЗУ, под ценой
    //  Бристоль — QR слева ВВЕРХУ, над ценой
    //  если QR не найден: название над ценой -> КБ, под ценой -> Бристоль
    static bool Has(List<W> words, params string[] parts) =>
        words.Any(x => { var t = x.Text.ToLowerInvariant(); return parts.Any(s => t.Contains(s)); });

    static List<Row> OrNotFound(List<Row> r, string file) =>
        r.Count > 0 ? r : new List<Row> { new Row(file, "НЕ НАЙДЕНО", null, "") };

    public static (string Key, List<Row> Rows) Auto(List<W> words, List<QrBox> qrs, string file)
    {
        var promo = Promo(words, file);
        if (promo.Count > 0) return ("", promo);

        if (Has(words, "агротек", "гротек"))
            return ("agrotek", OrNotFound(Agrotek(words, file), file));

        if (Has(words, "розничн", "озничн") && Has(words, "оптов"))
            return ("optovik", OrNotFound(Optovik(words, file), file));

        if (Has(words, "макеров", "акеров"))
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

            // запасной признак: где название относительно цены
            bool InX(W x) => x.Cx >= pr.Left - 2.5 * pr.H && x.Cx <= pr.Right + 2.2 * pr.H
                             && LettersRx.IsMatch(x.Text) && !Skip.Contains(x.Text);
            int nAbove = words.Count(x => InX(x) && x.Cy < pr.Top && x.Cy > pr.Top - 3.0 * pr.H);
            int nBelow = words.Count(x => InX(x) && x.Cy > pr.Bottom && x.Cy < pr.Bottom + 2.8 * pr.H);
            if (nAbove > nBelow) return ("krasnoe", OrNotFound(Kb(words, file), file));
            if (nBelow > nAbove) return ("bristol", OrNotFound(Bristol(words, file), file));
        }
        return ("", new List<Row> { new Row(file, "НЕ НАЙДЕНО", null, "") });
    }

    // ---------- Агротек ----------
    public static List<Row> Agrotek(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var e in words.Where(x => x.Text.StartsWith("Ед", StringComparison.OrdinalIgnoreCase)))
        {
            var code = words.Where(x => Code6.IsMatch(x.Text) && Math.Abs(x.Cy - e.Cy) < e.H && x.Left > e.Right)
                            .OrderBy(x => x.Left).FirstOrDefault();
            double xl = e.Left - e.H;
            double xr = code != null ? code.Right + e.H : e.Left + e.H * 22;

            var p = words.Where(x => x.Text.StartsWith("Цена", StringComparison.OrdinalIgnoreCase)
                                     && x.Cx >= xl && x.Cx <= xr && x.Top > e.Bottom)
                         .OrderBy(x => x.Top).FirstOrDefault();
            if (p == null) continue;

            var pw = words.Where(x => x != p && Math.Abs(x.Cy - p.Cy) < p.H && x.Left >= p.Right - 2
                                      && x.Left <= xr && Regex.IsMatch(x.Text, @"\d"))
                          .OrderBy(x => x.Left).FirstOrDefault();
            decimal? price = null;
            if (pw != null)
            {
                var s = Regex.Replace(pw.Text.Replace(',', '.'), @"[^\d.]", "");
                if (decimal.TryParse(s, System.Globalization.NumberStyles.Number,
                        System.Globalization.CultureInfo.InvariantCulture, out var v)) price = v;
            }

            var nameWords = words.Where(x => x != code && x != e && x != p
                                             && x.Cx >= xl && x.Cx <= xr
                                             && x.Cy > e.Cy + e.H * 0.7 && x.Cy < p.Cy - p.H * 0.6);
            rows.Add(new Row(file, JoinLines(nameWords), price, code?.Text ?? ""));
        }
        return rows;
    }

    // ---------- Оптовик: РОЗНИЧНАЯ / ОПТОВАЯ, берём розничную ----------
    public static List<Row> Optovik(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var a in words.Where(x => x.Text.StartsWith("РОЗНИЧ", StringComparison.OrdinalIgnoreCase)))
        {
            var o = words.Where(x => x.Text.StartsWith("ОПТОВ", StringComparison.OrdinalIgnoreCase)
                                     && Math.Abs(x.Cy - a.Cy) < a.H && x.Left > a.Right)
                         .OrderBy(x => x.Left).FirstOrDefault();
            double xl = a.Left - a.H * 1.5;
            double split = o != null ? o.Left - a.H * 0.5 : a.Left + a.H * 12;
            double xr = o != null ? o.Left + (o.Left - a.Left) : a.Left + a.H * 24;

            var integer = words.Where(x => NumRx.IsMatch(x.Text) && x.Cx >= xl && x.Cx < split
                                           && x.Top > a.Bottom - 2 && x.Top < a.Bottom + a.H * 6)
                               .OrderByDescending(x => x.H).FirstOrDefault();
            decimal? price = integer != null ? MakePrice(integer, words, split + a.H) : null;

            var nameWords = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy < a.Top && x.Cy > a.Cy - a.H * 9
                                             && !NoiseRx.IsMatch(x.Text) && !Skip.Contains(x.Text));
            var name = JoinLines(nameWords);
            name = Regex.Replace(name, @"\bв\s+ас+\s*-?\s*те\b", "", RegexOptions.IgnoreCase).Trim();

            var code = words.Where(x => Regex.IsMatch(x.Text, @"^\d{4,6}$") && x.Cx > split && x.Cy < a.Top && x.Cy > a.Cy - a.H * 9)
                            .OrderBy(x => x.Cy).FirstOrDefault();
            rows.Add(new Row(file, name, price, code?.Text ?? ""));
        }
        return rows;
    }

    // ---------- Юкидим: шапка "Макеров А.В. ИП | дата", имя, крупная цена ----------
    public static List<Row> Yukidim(List<W> words, string file)
    {
        var rows = new List<Row>();
        var dates = words.Where(x => DateRx.IsMatch(x.Text)).ToList();
        foreach (var d in dates)
        {
            var rowWords = words.Where(x => x != d && Math.Abs(x.Cy - d.Cy) < d.H * 0.7).ToList();
            var prev = dates.Where(x => x != d && Math.Abs(x.Cy - d.Cy) < d.H && x.Right < d.Left)
                            .OrderByDescending(x => x.Right).FirstOrDefault();
            var next = dates.Where(x => x != d && Math.Abs(x.Cy - d.Cy) < d.H && x.Left > d.Right)
                            .OrderBy(x => x.Left).FirstOrDefault();
            double xl, xr;
            if (prev != null)
            {
                var f = rowWords.Where(x => x.Left > prev.Right).OrderBy(x => x.Left).FirstOrDefault();
                xl = f != null ? (prev.Right + f.Left) / 2 : prev.Right;
            }
            else
            {
                var f = rowWords.Where(x => x.Right < d.Left).OrderBy(x => x.Left).FirstOrDefault();
                xl = f != null ? f.Left - d.H : d.Left - 6 * d.H;
            }
            if (next != null)
            {
                var f = rowWords.Where(x => x.Left > d.Right).OrderBy(x => x.Left).FirstOrDefault();
                xr = f != null ? (d.Right + f.Left) / 2 : d.Right + d.H;
            }
            else xr = d.Right + 2.5 * d.H;

            var body = words.Where(x => x.Cx >= xl && x.Cx <= xr && x.Cy > d.Cy + d.H * 0.8 && x.Cy < d.Cy + d.H * 18).ToList();
            var integer = body.Where(x => NumRx.IsMatch(x.Text) && x.H >= d.H * 1.3)
                              .OrderByDescending(x => x.H).FirstOrDefault();
            decimal? price = integer != null ? MakePrice(integer, body, xr) : null;
            double limit = integer != null ? integer.Top + integer.H * 0.3 : d.Cy + d.H * 7;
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
                                                   && LettersRx.IsMatch(x.Text) && !Skip.Contains(x.Text)));
            var price = MakePrice(p, words, p.Right + 2.0 * p.H);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code));
        }
        return rows;
    }

    // ---------- Бристоль: название СНИЗУ цены ----------
    public static List<Row> Bristol(List<W> words, string file)
    {
        var rows = new List<Row>();
        foreach (var p in BigNumbers(words))
        {
            var region = words.Where(x => x.Cx >= p.Left - 3.2 * p.H && x.Cx <= p.Right + 2.2 * p.H).ToList();
            var name = JoinLines(region.Where(x => x.Cy > p.Bottom - p.H * 0.1 && x.Cy < p.Bottom + p.H * 2.8
                                                   && LettersRx.IsMatch(x.Text) && !Skip.Contains(x.Text)
                                                   && x.Right - x.Left >= x.H * 0.7));
            var price = MakePrice(p, words, p.Right + 2.2 * p.H);
            var code = region.FirstOrDefault(x => Ean13.IsMatch(x.Text))?.Text ?? "";
            rows.Add(new Row(file, name, price, code));
        }
        return rows;
    }
}
