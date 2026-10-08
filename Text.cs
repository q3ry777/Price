using System.Text.RegularExpressions;

// Очистка текста OCR: латинские буквы-двойники в русских словах, цифры/буквы в количествах,
// фильтр мусорных токенов («1», «шт», «Ед.:», «P», шапка ООО «Агротек Маркет»).
static class Txt
{
    static readonly Dictionary<char, char> L2C = new()
    {
        ['A'] = 'А', ['a'] = 'а', ['B'] = 'В', ['C'] = 'С', ['c'] = 'с', ['E'] = 'Е', ['e'] = 'е', ['H'] = 'Н',
        ['K'] = 'К', ['k'] = 'к', ['M'] = 'М', ['m'] = 'т', ['O'] = 'О', ['o'] = 'о', ['P'] = 'Р', ['p'] = 'р',
        ['T'] = 'Т', ['X'] = 'Х', ['x'] = 'х', ['y'] = 'у', ['Y'] = 'У', ['u'] = 'и', ['n'] = 'п', ['r'] = 'г',
        ['b'] = 'ь'
    };
    static readonly Regex Cyr = new(@"[А-Яа-яЁё]", RegexOptions.Compiled);
    static readonly Regex Lat = new(@"[A-Za-z]", RegexOptions.Compiled);
    static readonly Regex Qty = new(@"^([\dоОoOзЗ]+(?:[.,][\dоОoOзЗ]+)?)(г|гр|кг|мл|л|шт|%)(\.?)$",
                                    RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static string Fix(string w)
    {
        if (w.Length == 0) return w;
        w = w.Replace('Ⅲ', 'Ш');
        w = Regex.Replace(w, @"^(\d[\d.,оОoO]*)r$", "$1г");
        w = Regex.Replace(w, @"^(\d[\d.,оОoO]*)[πn]$", "$1л");
        w = w.Replace('π', 'п');
        w = Regex.Replace(w, @"^(\d+[.,]?\d*)\.(г|кг|мл|л)$", "$1$2");                 // 0,7.л -> 0,7л
        // «ЗБОг» -> «360г»: число из букв-двойников перед единицей
        var lm = Regex.Match(w, @"^([ЗзБбОо\d]{2,4})(г|кг|мл|л)$");
        if (lm.Success && !Regex.IsMatch(lm.Groups[1].Value, @"^\d+$") && Regex.IsMatch(lm.Groups[1].Value, @"[ЗзБб\d]"))
            w = new string(lm.Groups[1].Value.Select(c => c switch { 'З' or 'з' => '3', 'Б' or 'б' => '6', 'О' or 'о' => '0', _ => c }).ToArray())
                + lm.Groups[2].Value;

        bool hasCyr = Cyr.IsMatch(w), hasLat = Lat.IsMatch(w);
        if (hasCyr && hasLat)
            w = new string(w.Select(c => L2C.TryGetValue(c, out var r) ? r : c).ToArray());
        else if (hasLat && !hasCyr && w.Any(char.IsDigit) && !Qty.IsMatch(w)
                 && w.Where(c => c is >= 'A' and <= 'Z' or >= 'a' and <= 'z').All(L2C.ContainsKey))
        {
            // «6ymara», «3EMMA» — русское слово, прочитанное латиницей и цифрами
            w = new string(w.Select(c => L2C.TryGetValue(c, out var r) ? r : c).ToArray());
            if (w.StartsWith('3')) w = "З" + w[1..];
            if (w.StartsWith('6')) w = "б" + w[1..];
        }
        else if (hasLat && !hasCyr && w.Count(char.IsLetter) >= 3
                 && w.Where(char.IsLetter).All(L2C.ContainsKey) && w.Any(c => "Hnrumyb".Contains(c)))
        {
            // «AHaHac», «MHKC», «Manro» — русское слово, целиком прочитанное латиницей
            // (буквы H/n/r/u/m/y/b в русском тексте — это н/п/г/и/т/у/ь; «COCA», «TOCT» не трогаем)
            w = new string(w.Select(c => L2C.TryGetValue(c, out var r) ? r : c).ToArray());
        }

        var m = Qty.Match(w);
        if (m.Success && char.IsDigit(m.Groups[1].Value[0]))
        {
            var num = m.Groups[1].Value.Replace('о', '0').Replace('О', '0').Replace('o', '0').Replace('O', '0')
                                       .Replace('з', '3').Replace('З', '3');
            return num + m.Groups[2].Value + m.Groups[3].Value;
        }

        if (Cyr.Matches(w).Count >= 2)
        {
            // цифры внутри русских слов: «Б3МЖ» -> «БЗМЖ», «Че6у» -> «Чебу», «63мж» -> «бзмж»
            var s = w.ToCharArray();
            for (int pass = 0; pass < 2; pass++)
                for (int i = 0; i < s.Length; i++)
                {
                    if (s[i] is not ('0' or '3' or '6')) continue;
                    var nb = new[] { i - 1, i + 1 }.Where(j => j >= 0 && j < s.Length)
                                                   .Select(j => s[j]).Where(c => Cyr.IsMatch(c.ToString())).ToList();
                    if (nb.Count == 0) continue;
                    char lo = s[i] switch { '0' => 'о', '3' => 'з', _ => 'б' };
                    s[i] = nb.Any(char.IsUpper) ? char.ToUpperInvariant(lo) : lo;
                }
            w = new string(s);
        }
        return w;
    }

    public static bool IsFullHeader(string t)
    {
        var l = t.ToLowerInvariant();
        return l.Contains("аркет") || l.Contains("маркет") || l.Contains("mapkem") || l.Contains("apkem")
               || l.Contains("pomek") || l.Contains("ромек") || l.Contains("аркео");
    }

    public static bool IsHeaderText(string t)
    {
        var l = t.ToLowerInvariant();
        return IsFullHeader(t) || Regex.IsMatch(l, @"^[\""“«]?[оo0]{3}\b") || l.Contains("\"агрот")
               || l.Contains("свооо") || Regex.IsMatch(l, @"(^|[^\d.,])[оo0]{3}$");
    }

    static readonly Regex LetterRun = new(@"[^\W\d_]+", RegexOptions.Compiled);

    // Оставить ли токен в названии товара.
    public static bool Keep(string t)
    {
        if (t.Length == 0) return false;
        if (Regex.IsMatch(t, @"^\d{6}$|^\d{13}$")) return false;
        if (!Regex.IsMatch(t, @"[\w№]")) return false;
        if ("\"“«".Contains(t[0]) || IsHeaderText(t)) return false;
        if (LetterRun.Matches(t).Select(x => x.Length).DefaultIfEmpty(0).Max() >= 3) return true;
        if (Regex.IsMatch(t, @"^\d+([.,]\d+)?(г|гр|кг|мл|л|шт|пак|%)\.?$", RegexOptions.IgnoreCase)) return true;
        if (Regex.IsMatch(t, @"^№\s*\d+$")) return true;
        if (Regex.IsMatch(t, @"^сл[.*]?\d*$", RegexOptions.IgnoreCase)) return true;   // «2 сл*4» — число слоёв
        if (Regex.IsMatch(t, @"^\d+\*$")) return true;
        if (Regex.IsMatch(t, @"^[^\W\d_]{1,2}/[^\W\d_]{1,3}\.?$")) return true;   // ж/б, в/к, м/уп
        if (Regex.IsMatch(t, @"^\d+-?[^\W\d_]{1,2}$")) return true;              // 2-х
        if (Regex.IsMatch(t, @"^\d{1,3}$") && t != "1") return true;             // 7 дней, 4 фрукта
        return false;
    }
}
