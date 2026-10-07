using System.Text.RegularExpressions;

// Source: «код» (колонка кода в Лист2), «справочник», «поиск» (нечёткое сопоставление), «вы» (окно проверки).
// Cands — лучшие варианты из Лист2 для окна проверки.
record MatchResult(Row Tag, int ListRow, string ListName, double Score, string Status, string Reason,
                   string Source = "поиск", List<string>? Cands = null);

static class Matcher
{
    static readonly HashSet<string> Gen = new()
    {
        "жб","стб","плб","тп","му","муп","дп","пэт","пач","пак","тм","ооо",
        "для","при","под","без","шт","кг","мл","гр","руб","сл","бзмж"
    };

    static readonly Regex QtyRx = new(@"(\d+(?:[.,]\d+)?)\s*(кг|гр|г|мл|л)\b", RegexOptions.Compiled);
    static readonly Regex AbbrRx = new(@"\b([а-я]{1,3})/([а-я]{1,3})\b", RegexOptions.Compiled);
    static readonly Regex WordRx = new(@"[а-яa-z]{2,}", RegexOptions.Compiled);
    static readonly Regex ParenRx = new(@"\([^)]*\)", RegexOptions.Compiled);
    static readonly Regex LayerRx = new(@"\bслойн\w*|\bслоя\b|\bслой\b|\bсл\b", RegexOptions.Compiled);
    static readonly Dictionary<char, string> Tr = "a=а b=б c=к d=д e=е f=ф g=г h=х i=и j=дж k=к l=л m=м n=н o=о p=п q=к r=р s=с t=т u=у v=в w=в x=кс y=й z=з"
        .Split(' ').ToDictionary(x => x[0], x => x[2..]);

    static string Norm(string s)
    {
        s = s.ToLowerInvariant().Replace('ё', 'е').Replace('\\', '/');
        s = ParenRx.Replace(s, " ");
        s = s.Replace("в собственном соку", "сс").Replace("ср-во", "средство")
             .Replace("т/бумага", "бумага туалетная").Replace("изделия", "изд")
             .Replace("помидорчики", "помидоры")
             .Replace("з/паста", "зпаста").Replace("зубная паста", "зпаста").Replace("паста зубная", "зпаста");
        s = Regex.Replace(s, "рулонов|рулона|рулон", "рул");
        s = LayerRx.Replace(s, " ");
        s = AbbrRx.Replace(s, "$1$2");
        return s;
    }

    static List<double> Qty(string s)
    {
        var r = new List<double>();
        foreach (Match m in QtyRx.Matches(s))
        {
            double v = double.Parse(m.Groups[1].Value.Replace(',', '.'), System.Globalization.CultureInfo.InvariantCulture);
            r.Add(m.Groups[2].Value is "кг" or "л" ? v * 1000 : v);
        }
        return r;
    }

    static string Translit(string t) =>
        t.All(c => c >= 'a' && c <= 'z') ? string.Concat(t.Select(c => Tr[c])) : t;

    static string[] Toks(string s) =>
        WordRx.Matches(s).Select(m => Translit(m.Value)).Where(t => !Gen.Contains(t))
              .Select(t => t.Length > 5 ? t[..5] : t).ToArray();

    static int Lev(string a, string b)
    {
        var d = new int[b.Length + 1];
        for (int j = 0; j <= b.Length; j++) d[j] = j;
        for (int i = 1; i <= a.Length; i++)
        {
            int prev = d[0]; d[0] = i;
            for (int j = 1; j <= b.Length; j++)
            {
                int tmp = d[j];
                d[j] = Math.Min(Math.Min(d[j] + 1, d[j - 1] + 1), prev + (a[i - 1] != b[j - 1] ? 1 : 0));
                prev = tmp;
            }
        }
        return d[b.Length];
    }

    static bool Eq(string a, string b) => a == b || (a.Length >= 4 && b.Length >= 4 && Lev(a, b) <= 1);

    static readonly Regex PctRx = new(@"(\d+(?:[.,]\d+)?)\s*%", RegexOptions.Compiled);
    static readonly Regex NoRx = new(@"№\s*(\d+)", RegexOptions.Compiled);

    static List<double> Pct(string s) => PctRx.Matches(s)
        .Select(x => double.Parse(x.Groups[1].Value.Replace(',', '.'), System.Globalization.CultureInfo.InvariantCulture)).ToList();
    static List<string> Nos(string s) => NoRx.Matches(s).Select(x => x.Groups[1].Value).ToList();

    // Жирность/крепость (2,5% / 1,5%) и номер (№1 / №2) различают похожие товары.
    static double PctBonus(string a, string b)
    {
        var pa = Pct(a); var pb = Pct(b);
        return pa.Count > 0 && pb.Count > 0 && pa.Any(x => pb.Any(y => Math.Abs(x - y) < 0.01)) ? 0.05 : 0;
    }

    static double Extra(string a, string b)
    {
        double k = 1;
        var pa = Pct(a); var pb = Pct(b);
        if (pa.Count > 0 && pb.Count > 0 && !pa.Any(x => pb.Any(y => Math.Abs(x - y) < 0.01))) k *= 0.6;
        var na = Nos(a); var nb = Nos(b);
        if (na.Count > 0 && nb.Count > 0 && !na.Intersect(nb).Any()) k *= 0.6;
        return k;
    }

    // Вес слова по редкости в Лист2: «банановый» важнее, чем «добрый» или «печенье».
    static Dictionary<string, int> df = new();
    static int docs = 1;
    static double Idf(string t) => Math.Log((docs + 1.0) / ((df.TryGetValue(t, out var c) ? c : 0) + 1.0)) + 1.0;

    static (double Score, bool Close) Score(string[] ta, string[] tb, List<double> qa, List<double> qb)
    {
        if (ta.Length == 0 || tb.Length == 0) return (0, false);
        var used = new HashSet<int>();
        double wm = 0;
        foreach (var a in ta)
            for (int j = 0; j < tb.Length; j++)
                if (!used.Contains(j) && Eq(a, tb[j])) { used.Add(j); wm += Idf(tb[j]); break; }
        double wa = ta.Sum(Idf), wb = tb.Sum(Idf);
        double s = 0.5 * (2.0 * wm / (wa + wb) + wm / Math.Min(wa, wb));
        bool close = false;
        if (qa.Count > 0 && qb.Count > 0)
        {
            double best = qa.SelectMany(x => qb.Select(y => Math.Abs(x - y) / Math.Max(x, y))).Min();
            if (best <= 0.001) s += 0.05; // объём/вес совпал точно
            else if (best <= 0.10) { close = true; s *= 0.9; }
            else s *= 0.5;
        }
        return (s, close);
    }

    public static string Clean(string s) => Regex.Replace(s ?? "", @"\s+", " ").Trim();

    // Ключ названия для справочника: нормализованные основы слов.
    public static string Key(string name) => string.Join(" ", Toks(Norm(name ?? "")));

    public static List<MatchResult> Run(List<Row> tags, List<(int Row, string Name)> list, string chain,
                                        Dictionary<string, int>? codeIndex)
    {
        var byName = new Dictionary<string, (int Row, string Name)>();
        foreach (var x in list) byName.TryAdd(Clean(x.Name).ToUpperInvariant(), x);
        var items = list.Select(x =>
        {
            var n = Norm(x.Name);
            return (x.Row, x.Name, N: n, Tok: Toks(n), Q: Qty(n));
        }).ToList();
        docs = Math.Max(1, items.Count);
        df = new Dictionary<string, int>();
        foreach (var it in items)
            foreach (var tk in it.Tok.Distinct())
                df[tk] = df.TryGetValue(tk, out var c) ? c + 1 : 1;

        var res = new List<MatchResult>();
        foreach (var t in tags)
        {
            // 1) точное совпадение по коду из колонки кода/штрихкода в Лист2
            var code = Regex.Replace(t.Code ?? "", @"\D", "");
            if (t.Price != null && codeIndex != null && code.Length >= 4 && codeIndex.TryGetValue(code, out var cRow))
            {
                var hit = list.First(x => x.Row == cRow);
                res.Add(new(t, hit.Row, hit.Name, 1, "OK", "", "код")); continue;
            }
            // 2) справочник (подтверждённые вами ранее соответствия)
            var known = Dict.Find(chain, t);
            if (known == Dict.Skip)
            { res.Add(new(t, 0, "", 0, "Не найдено", "в справочнике отмечено «не записывать»", "справочник")); continue; }
            if (known != null && t.Price != null && byName.TryGetValue(Clean(known).ToUpperInvariant(), out var kn))
            { res.Add(new(t, kn.Row, kn.Name, 1, "OK", "", "справочник")); continue; }

            if (t.Name == "НЕ НАЙДЕНО" || t.Name.StartsWith("ОШИБКА"))
            { res.Add(new(t, 0, "", 0, "Не найдено", "ценник на фото не распознан")); continue; }
            if (string.IsNullOrWhiteSpace(t.Name))
            { res.Add(new(t, 0, "", 0, "Не найдено", "название не распознано")); continue; }
            if (t.Price is null)
            { res.Add(new(t, 0, "", 0, "Не найдено", "цена не распознана")); continue; }

            var n = Norm(t.Name);
            var ta = Toks(n); var qa = Qty(n);
            var sc = items.Select(it => (it, r: Score(ta, it.Tok, qa, it.Q)))
                          .Select(x => (x.it, r: (Score: Math.Min(1.0, (x.r.Score + PctBonus(n, x.it.N)) * Extra(n, x.it.N)), x.r.Close)))
                          .OrderByDescending(x => x.r.Score).Take(8).ToList();
            var cands = sc.Where(x => x.r.Score > 0.2).Select(x => Clean(x.it.Name)).ToList();
            if (sc.Count == 0) { res.Add(new(t, 0, "", 0, "Не найдено", "Лист2 пуст")); continue; }
            var best = sc[0]; double second = sc.Count > 1 ? sc[1].r.Score : 0;

            if (best.r.Score < 0.6)
                res.Add(new(t, 0, "", best.r.Score, "Не найдено",
                    $"нет похожего товара в Лист2 (лучшее совпадение {Math.Round(best.r.Score * 100)}%)", "поиск", cands));
            else if (best.r.Score - second <= 0.05)
                res.Add(new(t, 0, "", best.r.Score, "Не найдено",
                    $"неоднозначно: {Clean(best.it.Name)} / {Clean(sc[1].it.Name)}", "поиск", cands));
            else
            {
                bool ok = best.r.Score >= 0.78 && !best.r.Close;
                res.Add(new(t, best.it.Row, best.it.Name, best.r.Score, ok ? "OK" : "Проверить", "", "поиск", cands));
            }
        }
        return res;
    }
}
