using System.Collections.Concurrent;
using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using Microsoft.Playwright;

// Парсеры цен сетей-конкурентов (Петропавловск-Камчатский): «Красное&Белое» (сайт, через браузер Playwright)
// и «Бристоль» (сайт блокирует автосбор — товары сохраняет кнопка в браузере, программа собирает Excel из файлов).
// Работает и на этом ПК, и на сервере (клиент отправляет параметры и файлы Бристоля, получает Excel).

record ParseCat(string Id, string Title);
record ParseOptions(string Network, List<string>? Categories, bool Show, int Threads = 1);   // Network: "kb" | "kb-cats" | "bristol" (из файлов) | "bristol-auto"

sealed class ParseException : Exception
{
    public ParseException(string message) : base(message) { }
}

sealed class ParsedRow
{
    public string Id = "", XmlId = "", SubCat = "", Name = "", Country = "", Volume = "", Abv = "", Url = "";
    public string Type = "", Stickers = "", Amount = "";
    public List<string> Categories = new();
    public decimal? Price, Regular, Promo, PriceTo, Dco;
    public bool From, Hidden;
    public int? Remnants, Shops;
}

static class PJson
{
    public static decimal? Num(JsonElement e)
    {
        decimal v;
        switch (e.ValueKind)
        {
            case JsonValueKind.Number: if (!e.TryGetDecimal(out v)) return null; break;
            case JsonValueKind.String:
                if (!decimal.TryParse(e.GetString(), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return null;
                break;
            default: return null;
        }
        return v > 0 ? v : null;
    }

    public static string Str(JsonElement o, string name)
    {
        if (o.ValueKind != JsonValueKind.Object || !o.TryGetProperty(name, out var v)) return "";
        return v.ValueKind switch
        {
            JsonValueKind.String => v.GetString() ?? "",
            JsonValueKind.Number => v.GetRawText(),
            JsonValueKind.True => "true",
            _ => ""
        };
    }

    public static decimal? NumOf(JsonElement o, string name) =>
        o.ValueKind == JsonValueKind.Object && o.TryGetProperty(name, out var v) ? Num(v) : null;

    public static int? IntOf(JsonElement o, string name) =>
        o.ValueKind == JsonValueKind.Object && o.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out var i) ? i : null;
}

// ---------- браузер (Playwright) ----------
static class BrowserHost
{
    public static string DataDir => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr");

    // mode: "headless" — без окна; "hidden" — окно за пределами экрана; "show" — обычное окно.
    // Сначала установленный Chrome, иначе Chromium от Playwright (при первом запуске скачивается один раз).
    public static async Task<(IBrowserContext Ctx, IPage Page)> Launch(IPlaywright pw, string profile, string mode, Action<string> log, bool stealth = false)
    {
        string dir = Path.Combine(DataDir, profile);
        Directory.CreateDirectory(dir);

        var args = new List<string>();
        if (mode == "hidden") args.Add("--window-position=-32000,-32000");
        if (stealth) args.Add("--disable-blink-features=AutomationControlled");

        Task<IBrowserContext> Open(string? channel) => pw.Chromium.LaunchPersistentContextAsync(dir, new BrowserTypeLaunchPersistentContextOptions
        {
            Channel = channel,
            Headless = mode == "headless",
            Locale = "ru-RU",
            ViewportSize = new ViewportSize { Width = 1366, Height = 900 },
            Args = args,
            IgnoreDefaultArgs = stealth ? new[] { "--enable-automation" } : null,
        });

        IBrowserContext ctx;
        try { ctx = await Open("chrome"); }
        catch (PlaywrightException)
        {
            try { ctx = await Open(null); }
            catch (PlaywrightException)
            {
                log("Скачиваю браузер Chromium для парсера (один раз, ~150 МБ)…");
                int code = await Task.Run(() => Microsoft.Playwright.Program.Main(new[] { "install", "chromium" }));
                if (code != 0) throw new ParseException("Не удалось скачать браузер Chromium (проверьте интернет) или установите Google Chrome.");
                ctx = await Open(null);
            }
        }
        if (stealth) await ctx.AddInitScriptAsync("Object.defineProperty(navigator, 'webdriver', { get: () => undefined });");
        var page = ctx.Pages.Count > 0 ? ctx.Pages[0] : await ctx.NewPageAsync();
        return (ctx, page);
    }

    // Если браузер в прошлый раз закрыли аварийно, сбрасываем отметку — чтобы не было окна «Восстановить страницы».
    static void FixProfileExit(string dir)
    {
        foreach (var f in new[] { Path.Combine(dir, "Default", "Preferences"), Path.Combine(dir, "Local State") })
        {
            try
            {
                if (!File.Exists(f)) continue;
                var t = File.ReadAllText(f);
                var n = t.Replace("\"exit_type\":\"Crashed\"", "\"exit_type\":\"Normal\"").Replace("\"exited_cleanly\":false", "\"exited_cleanly\":true");
                if (n != t) File.WriteAllText(f, n);
            }
            catch { }
        }
    }

    static string? FindChrome()
    {
        var pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        var pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        var la = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        foreach (var p in new[]
        {
            Path.Combine(pf, "Google", "Chrome", "Application", "chrome.exe"), Path.Combine(pf86, "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(la, "Google", "Chrome", "Application", "chrome.exe"),
            Path.Combine(pf86, "Microsoft", "Edge", "Application", "msedge.exe"), Path.Combine(pf, "Microsoft", "Edge", "Application", "msedge.exe"),
        })
            if (File.Exists(p)) return p;
        return null;
    }

    // Обычный установленный Chrome/Edge, запущенный как у пользователя (без флагов автоматизации), + управление по порту отладки.
    // Для сайтов, которые блокируют браузер, запущенный из Playwright.
    public static async Task<(IBrowserContext Ctx, IPage Page, Func<Task> Close)> LaunchCdp(IPlaywright pw, string profile, bool show, Action<string> log)
    {
        var exe = FindChrome() ?? throw new ParseException("Не найден установленный Google Chrome или Edge.");
        string dir = Path.Combine(DataDir, profile);
        Directory.CreateDirectory(dir);
        FixProfileExit(dir);
        int port;
        {
            var l = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
            l.Start();
            port = ((System.Net.IPEndPoint)l.LocalEndpoint).Port;
            l.Stop();
        }
        var psi = new System.Diagnostics.ProcessStartInfo(exe) { UseShellExecute = false };
        foreach (var a in new[] { $"--remote-debugging-port={port}", $"--user-data-dir={dir}", "--no-first-run", "--no-default-browser-check", "--lang=ru-RU", "--window-size=1366,900" })
            psi.ArgumentList.Add(a);
        foreach (var a in new[] { "--disable-session-crashed-bubble", "--hide-crash-restore-bubble" }) psi.ArgumentList.Add(a);
        if (!show) psi.ArgumentList.Add("--window-position=-32000,-32000");
        psi.ArgumentList.Add("about:blank");
        var proc = System.Diagnostics.Process.Start(psi) ?? throw new ParseException("Не удалось запустить Chrome.");
        log("Запущен обычный Chrome (" + Path.GetFileName(exe) + ")");
        using var http = new HttpClient();
        IBrowser? browser = null;
        for (int i = 0; i < 40 && browser == null; i++)
        {
            await Task.Delay(500);
            try
            {
                await http.GetStringAsync($"http://127.0.0.1:{port}/json/version");
                browser = await pw.Chromium.ConnectOverCDPAsync($"http://127.0.0.1:{port}");
            }
            catch { }
        }
        if (browser == null)
        {
            try { proc.Kill(true); } catch { }
            throw new ParseException("Chrome не открыл порт отладки.");
        }
        var ctx = browser.Contexts.Count > 0 ? browser.Contexts[0] : await browser.NewContextAsync();
        var page = ctx.Pages.Count > 0 ? ctx.Pages[0] : await ctx.NewPageAsync();
        return (ctx, page, async () =>
        {
            // штатное закрытие браузера (иначе при следующем запуске Edge/Chrome предлагает «Восстановить страницы»)
            try { var cdp = await browser.NewBrowserCDPSessionAsync(); await cdp.SendAsync("Browser.close"); } catch { }
            try { await Task.Run(() => proc.WaitForExit(8000)); } catch { }
            try { if (!proc.HasExited) proc.Kill(true); } catch { }
            FixProfileExit(dir);
        });
    }

    public static async Task SaveDebug(IPage page, string tag, Action<string> log)
    {
        try
        {
            Directory.CreateDirectory(DataDir);
            await page.ScreenshotAsync(new PageScreenshotOptions { Path = Path.Combine(DataDir, $"debug_{tag}.png") });
            await File.WriteAllTextAsync(Path.Combine(DataDir, $"debug_{tag}.html"), await page.ContentAsync());
            log($"   сохранил debug_{tag}.png и debug_{tag}.html в {DataDir} (адрес: {page.Url})");
        }
        catch (Exception ex) { log("   не удалось сохранить отладку: " + ex.Message); }
    }
}

// ---------- Красное&Белое ----------
static class KbParser
{
    internal const string Base = "https://krasnoeibeloe.ru";
    const string CityId = "3462";
    public const string CityName = "Петропавловск-Камчатский";
    const int MaxPages = 200;                                   // предохранитель на категорию
    const string ItemSel = ".catalog_product_item", EmptySel = ".catalog_container .info--warning";

    // Если со страницы каталога ничего не получится взять — используем этот список.
    public static readonly ParseCat[] Categories =
    {
        new("specpredlozheniya", "Спецпредложения"), new("vino", "Вино импорт"), new("__2", "Вино Россия"),
        new("vino-s-otsenkoy", "Вино с оценкой"), new("vino_igristoe_shampanskoe", "Вино игристое, вермут"),
        new("vodka_nastoyki", "Водка, настойки"), new("viski", "Виски, бурбон"),
        new("konyak_armanyak_brendi", "Коньяк, бренди"), new("rom_jin_tequila_liquor", "Текила, ром, ликер"),
        new("importnoe_pivo", "Пиво импорт"), new("rossiyskoe", "Пиво Россия"),
        new("energetiki_kokteyli", "Энергетики, коктейли"), new("soki-i-nektary", "Вода, соки, напитки"),
        new("sportpit_poleznyy_perekus", "Спортпит, полезный перекус"), new("__10", "Мясо, рыба, икра"),
        new("zamorozka-morozhenoe", "Заморозка, мороженое"), new("gotovaya_eda", "Готовая еда"),
        new("moloko_syry_yaytso", "Молоко, сыры, яйцо"), new("produkty", "Чай, кофе"),
        new("__3", "Бакалея, консервы"), new("shokolad-konfety-pechene", "Шоколад, конфеты"),
        new("khleb_pechene_vafli", "Хлеб, печенье"), new("sneki_2", "Снеки"), new("__17", "Сигареты, стики"),
        new("logic-iqos-ploom-glo", "Кальян, электронные устройства"),
        new("__14", "Товары для дома, игрушки"), new("korm_dlya_zhivotnykh", "Товары для животных"),
    };

    const string JsCategories = """
        () => {
          const seen = new Map();
          for (const a of document.querySelectorAll('a[href*="/catalog/"]')) {
            const m = new URL(a.href).pathname.match(/^\/catalog\/([^\/]+)\/$/);
            const t = a.textContent.trim();
            if (m && t && !seen.has(m[1])) seen.set(m[1], t);
          }
          return [...seen.entries()];
        }
        """;

    internal const string JsItems = """
        () => [...document.querySelectorAll('.catalog_product_item[id^="bx_"]')].map(e => {
          const a = e.querySelector('.product_item_name a');
          return {
            id: e.id.split('_').pop(),
            name: a ? a.textContent.trim() : '',
            url: a ? a.href : '',
            sub: (e.querySelector('.product-subtitle p') || {}).textContent?.trim() || '',
          };
        })
        """;

    const string JsPrices = """
        () => {
          const s = window.vmApp && vmApp.$store && vmApp.$store.state;
          if (!s || !Array.isArray(s.productsData)) return null;
          return { city: s.userCity, data: s.productsData };
        }
        """;

    const string JsLastPage = """
        () => Math.max(1, ...[...document.querySelectorAll('a[href*="PAGEN_1="]')]
          .map(a => +new URL(a.href).searchParams.get('PAGEN_1') || 1))
        """;

    internal static async Task<bool> OpenPage(IPage page, string url, Action<string> log, int tries = 3,
                                     string selector = ItemSel + ", " + EmptySel, int wait = 30)
    {
        for (int n = 0; n < tries; n++)
        {
            try
            {
                await page.GotoAsync(url, new PageGotoOptions { WaitUntil = WaitUntilState.DOMContentLoaded, Timeout = 60000 });
                await page.WaitForSelectorAsync(selector, new PageWaitForSelectorOptions { State = WaitForSelectorState.Attached, Timeout = wait * 1000 });
                return true;
            }
            catch (PlaywrightException)
            {
                log($"   ! таймаут/ошибка загрузки ({n + 1}/{tries}): {url}");
                await Task.Delay(3000);
            }
        }
        await BrowserHost.SaveDebug(page, "timeout", log);
        return false;
    }

    // Ждём, пока сайт сам подгрузит цены (поле price) для товаров страницы.
    static async Task<(string? City, Dictionary<string, JsonElement> Data)> WaitPrices(IPage page, List<string> ids, CancellationToken ct)
    {
        var end = DateTime.UtcNow.AddSeconds(15);
        string? city = null;
        var result = new Dictionary<string, JsonElement>();
        while (DateTime.UtcNow < end)
        {
            var st = await page.EvaluateAsync<JsonElement?>(JsPrices);
            if (st is { ValueKind: JsonValueKind.Object } s)
            {
                city = s.TryGetProperty("city", out var c) && c.ValueKind == JsonValueKind.String ? c.GetString() : null;
                result = new();
                if (s.TryGetProperty("data", out var arr) && arr.ValueKind == JsonValueKind.Array)
                    foreach (var p in arr.EnumerateArray()) result[PJson.Str(p, "product_id")] = p.Clone();
                if (ids.Count > 0 && ids.All(i => result.TryGetValue(i, out var p) && p.TryGetProperty("price", out _)))
                    return (city, result);
            }
            if (ct.IsCancellationRequested) break;
            await Task.Delay(500);
        }
        return (city, result);
    }

    // 'Россия, 0.7 л., 40%' -> страна, объём/вес, крепость
    static (string Country, string Volume, string Abv) ParseSubtitle(string sub)
    {
        string country = "", volume = "", abv = "";
        foreach (var p in sub.Split(',').Select(x => x.Trim()).Where(x => x.Length > 0))
        {
            if (Regex.IsMatch(p, @"\d+(\.\d+)?\s*%")) abv = p;
            else if (Regex.IsMatch(p, @"\d") && Regex.IsMatch(p, @"(л|г|кг|мл|шт)\.?$")) volume = p;
            else if (country.Length == 0) country = p;
        }
        return (country, volume, abv);
    }

    internal static async Task<(IBrowserContext Ctx, IPage Page)> OpenCatalog(IPlaywright pw, bool show, Action<string> log)
    {
        IBrowserContext? ctx = null;
        IPage? page = null;
        foreach (var mode in show ? new[] { "show" } : new[] { "headless", "hidden" })
        {
            (ctx, page) = await BrowserHost.Launch(pw, "kb_profile", mode, log);
            await ctx.AddCookiesAsync(new[]
            {
                new Cookie { Name = "userCityId", Value = CityId, Domain = "krasnoeibeloe.ru", Path = "/" },
                new Cookie { Name = "isCityConfirmed", Value = "1", Domain = "krasnoeibeloe.ru", Path = "/" },
                new Cookie { Name = "ageApproved", Value = "1", Domain = "krasnoeibeloe.ru", Path = "/" },
            });
            log($"Открываю каталог (режим: {mode})…");
            if (await OpenPage(page, Base + "/catalog/", log, 1, "a[href*=\"/catalog/viski/\"]", mode == "show" ? 180 : 40)) break;
            await ctx.CloseAsync();
            ctx = null;
            if (mode == "headless") log("Без окна сайт не открылся — пробую со скрытым окном.");
        }
        if (ctx == null || page == null)
            throw new ParseException("Не удалось открыть каталог. Включите «Показывать окно браузера»; отладочные файлы — в " + BrowserHost.DataDir);
        return (ctx, page);
    }

    static async Task<List<ParseCat>> SiteCategories(IPage page)
    {
        var onSite = await page.EvaluateAsync<JsonElement>(JsCategories);
        return onSite.EnumerateArray().Select(e => new ParseCat(e[0].GetString() ?? "", e[1].GetString() ?? ""))
            .Where(c => c.Id != "" && c.Id != "index.php").ToList();
    }

    // Актуальный список групп каталога с сайта (чтобы увидеть новые).
    public static async Task<List<ParseCat>> FetchCategories(bool show, Action<string> log)
    {
        using var pw = await Playwright.CreateAsync();
        var (ctx, page) = await OpenCatalog(pw, show, log);
        try
        {
            var cats = await SiteCategories(page);
            log($"На сайте групп: {cats.Count}");
            return cats;
        }
        finally { await ctx.CloseAsync(); }
    }

    sealed class KbState { public bool CityChecked; }
    sealed class Counters { public int Done; public int Allowed; }

    // wanted: Id категорий к сбору или null = все известные. threads: число параллельных вкладок (1–4).
    // Остановка (ct) — мягкая: собранное возвращается.
    public static async Task<List<ParsedRow>> Scrape(bool show, List<string>? wanted, int threads, Action<string> log,
                                                      Action<int, int> progress, CancellationToken ct)
    {
        var products = new Dictionary<string, ParsedRow>();
        using var pw = await Playwright.CreateAsync();
        var (ctx, page) = await OpenCatalog(pw, show, log);
        try
        {
            var known = Categories.ToDictionary(c => c.Id, c => c.Title);
            var site = await SiteCategories(page);
            var newOnes = site.Where(c => !known.ContainsKey(c.Id)).ToList();
            if (newOnes.Count > 0) log("Новые группы на сайте (нажмите «Обновить категории»): " + string.Join(", ", newOnes.Select(c => c.Title)));
            var titles = new Dictionary<string, string>();
            foreach (var c in site) titles.TryAdd(c.Id, c.Title);
            var cats = wanted != null
                ? wanted.Select(id => new ParseCat(id, titles.GetValueOrDefault(id, known.GetValueOrDefault(id, id)))).ToList()
                : site.Where(c => known.ContainsKey(c.Id)).ToList();
            if (cats.Count == 0) cats = Categories.ToList();
            log($"Категорий к сбору: {cats.Count}");

            threads = Math.Min(Math.Clamp(threads, 1, 4), cats.Count);
            if (threads > 1) log($"Потоков: {threads}");
            var queue = new ConcurrentQueue<(ParseCat Cat, int Idx)>(cats.Select((c, i) => (Cat: c, Idx: i + 1)));
            var retried = new ConcurrentDictionary<string, bool>();
            var cnt = new Counters { Allowed = threads };
            object gate = new();
            progress(0, cats.Count);

            async Task Worker(int wid)
            {
                var wp = wid == 0 ? page : await ctx.NewPageAsync();
                var ws = new KbState();
                try
                {
                    while (!ct.IsCancellationRequested && wid < Volatile.Read(ref cnt.Allowed) && queue.TryDequeue(out var job))
                    {
                        bool ok = await ScrapeCategory(wp, job.Cat, job.Idx, cats.Count, threads > 1 ? wid + 1 : 0, ws, products, gate, log, ct);
                        if (ok) { progress(Interlocked.Increment(ref cnt.Done), cats.Count); continue; }
                        if (Volatile.Read(ref cnt.Allowed) > 1)
                        {
                            int n = Interlocked.Decrement(ref cnt.Allowed);
                            log($"   Сайт отвечает с ошибками — снижаю число потоков до {n}.");
                        }
                        if (retried.TryAdd(job.Cat.Id, true)) queue.Enqueue(job);
                        else progress(Interlocked.Increment(ref cnt.Done), cats.Count);
                    }
                }
                finally { if (wid != 0) { try { await wp.CloseAsync(); } catch { } } }
            }

            await Task.WhenAll(Enumerable.Range(0, threads).Select(Worker));
            if (!queue.IsEmpty && !ct.IsCancellationRequested) await Worker(0);   // повторы, оставшиеся после снижения числа потоков
            progress(cats.Count, cats.Count);
        }
        finally { await ctx.CloseAsync(); }
        return products.Values.ToList();
    }

    // Одна категория: все страницы. false — первая страница не открылась (категория не собрана).
    static async Task<bool> ScrapeCategory(IPage page, ParseCat cat, int idx, int total, int wid, KbState ws,
                                           Dictionary<string, ParsedRow> products, object gate, Action<string> log, CancellationToken ct)
    {
        var (slug, title) = cat;
        string tag = wid > 0 ? $"#{wid} " : "";
        log($"{tag}[{idx}/{total}] {title}");
        var seenInCat = new HashSet<string>();
        int pagesEst = 1;
        for (int pnum = 1; pnum <= MaxPages && !ct.IsCancellationRequested; pnum++)
        {
            string url = $"{Base}/catalog/{slug}/" + (pnum > 1 ? $"?PAGEN_1={pnum}" : "");
            if (!await OpenPage(page, url, log)) return pnum > 1;
            var items = (await page.EvaluateAsync<JsonElement>(JsItems)).EnumerateArray().ToList();
            if (items.Count == 0 && pnum == 1) { log($"{tag}   нет товаров в этом городе"); break; }
            var fresh = items.Where(it => !seenInCat.Contains(PJson.Str(it, "id"))).ToList();
            if (fresh.Count == 0) break;            // сайт вернул уже виденную страницу -> конец категории
            pagesEst = Math.Max(pagesEst, Math.Max(pnum, await page.EvaluateAsync<int>(JsLastPage)));
            var (city, prices) = await WaitPrices(page, fresh.Select(it => PJson.Str(it, "id")).ToList(), ct);

            if (!ws.CityChecked)
            {
                if (city != CityName) throw new ParseException($"Сайт показывает город «{city}», а не «{CityName}».");
                ws.CityChecked = true;
                log($"{tag}   город подтверждён: {city}");
            }

            int totalNow;
            lock (gate)
            {
                foreach (var it in fresh)
                {
                    string id = PJson.Str(it, "id");
                    seenInCat.Add(id);
                    if (products.TryGetValue(id, out var row))
                    {
                        if (!row.Categories.Contains(title)) row.Categories.Add(title);
                        continue;
                    }
                    prices.TryGetValue(id, out var p);
                    string itemUrl = PJson.Str(it, "url");
                    var path = Uri.TryCreate(itemUrl, UriKind.Absolute, out var u)
                        ? u.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries) : Array.Empty<string>();
                    var (country, volume, abv) = ParseSubtitle(PJson.Str(it, "sub"));
                    var price = PJson.NumOf(p, "price");
                    products[id] = new ParsedRow
                    {
                        Id = id, XmlId = PJson.Str(p, "xml_id"), Categories = { title },
                        SubCat = path.Length > 3 ? path[2] : "", Name = PJson.Str(it, "name"),
                        Country = country, Volume = volume, Abv = abv, Price = price,
                        From = p.ValueKind == JsonValueKind.Object && p.TryGetProperty("isPrefixPrice", out var ip) && ip.ValueKind == JsonValueKind.True,
                        Hidden = price == null, Amount = PJson.Str(p, "amount"), Url = itemUrl,
                    };
                }
                totalNow = products.Count;
            }
            log($"{tag}   стр. {pnum}/{pagesEst}: +{fresh.Count} (всего товаров: {totalNow})");
            try { await Task.Delay(Random.Shared.Next(1500, 3000), ct); } catch (OperationCanceledException) { }
        }
        return true;
    }

    public static byte[] Excel(List<ParsedRow> rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Цены");
        string[] head = { "ID", "Код (xml_id)", "Категория", "Подкатегория", "Наименование", "Страна", "Объём/вес", "Крепость",
                          "Цена, ₽", "Цена «от»", "Цена скрыта (акция)", "Остаток в городе", "Ссылка" };
        for (int c = 0; c < head.Length; c++) ws.Cell(1, c + 1).Value = head[c];
        int r = 1;
        foreach (var x in rows.OrderBy(x => x.Categories[0], StringComparer.Ordinal).ThenBy(x => x.Name, StringComparer.Ordinal))
        {
            r++;
            if (double.TryParse(x.Id, NumberStyles.Any, CultureInfo.InvariantCulture, out var idn)) ws.Cell(r, 1).Value = idn; else ws.Cell(r, 1).Value = x.Id;
            ws.Cell(r, 2).Value = x.XmlId;
            ws.Cell(r, 3).Value = string.Join(", ", x.Categories);
            ws.Cell(r, 4).Value = x.SubCat;
            ws.Cell(r, 5).Value = x.Name;
            ws.Cell(r, 6).Value = x.Country;
            ws.Cell(r, 7).Value = x.Volume;
            ws.Cell(r, 8).Value = x.Abv;
            if (x.Price is decimal p) ws.Cell(r, 9).Value = (double)p;
            ws.Cell(r, 10).Value = x.From ? "да" : "";
            ws.Cell(r, 11).Value = x.Hidden ? "да" : "";
            ws.Cell(r, 12).Value = x.Amount;
            ws.Cell(r, 13).Value = x.Url;
        }
        Style(ws, XLColor.FromHtml("#B5121B"), new double[] { 10, 10, 24, 22, 60, 14, 12, 10, 11, 9, 12, 11, 50 }, new[] { 9 }, r);

        var info = wb.AddWorksheet("Инфо");
        info.Cell(1, 1).Value = "Город"; info.Cell(1, 2).Value = CityName;
        info.Cell(2, 1).Value = "Дата выгрузки"; info.Cell(2, 2).Value = DateTime.Now.ToString("dd.MM.yyyy HH:mm");
        info.Cell(3, 1).Value = "Товаров"; info.Cell(3, 2).Value = rows.Count;
        info.Cell(4, 1).Value = "С ценой"; info.Cell(4, 2).Value = rows.Count(x => !x.Hidden);
        info.Cell(5, 1).Value = "Цена скрыта"; info.Cell(5, 2).Value = rows.Count(x => x.Hidden);
        info.Cell(6, 1).Value = "Примечание"; info.Cell(6, 2).Value = "Цены акционных товаров сайт не показывает («узнать в магазине»).";
        info.Column(1).Width = 16; info.Column(2).Width = 70;
        return Save(wb);
    }

    internal static void Style(IXLWorksheet ws, XLColor fill, double[] widths, int[] priceCols, int lastRow)
    {
        var h = ws.Row(1);
        h.Style.Font.Bold = true; h.Style.Font.FontColor = XLColor.White; h.Style.Fill.BackgroundColor = fill;
        h.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center; h.Style.Alignment.WrapText = true;
        for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
        foreach (int c in priceCols) if (lastRow > 1) ws.Range(2, c, lastRow, c).Style.NumberFormat.Format = "#,##0.00";
        ws.SheetView.FreezeRows(1);
        ws.RangeUsed()?.SetAutoFilter();
    }

    internal static byte[] Save(XLWorkbook wb)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        return ms.ToArray();
    }
}

// ---------- Бристоль (из файлов, сохранённых кнопкой в браузере) ----------
sealed record BristolFile(string Id, string Title, int Count, string SavedAt, string City, string Path, DateTime Mtime, List<JsonElement> Products);

static class BristolParser
{
    internal const string Base = "https://bristol.ru";
    public const string CityName = "Петропавловск-Камчатский";

    public static readonly ParseCat[] Categories =
    {
        new("294", "Сочная цена"), new("408", "Каталог скидок"), new("511", "День Рождения Бристоль"),
        new("119", "Вино Россия"), new("118", "Вино импорт"), new("120", "Вино игристое"),
        new("122", "Виски, Бурбон"), new("123", "Коньяк, Арманьяк"), new("121", "Водка, Настойка"),
        new("124", "Ром, Джин, Текила"), new("125", "Аперитив, Ликер, Бальзам, Вермут"),
        new("126", "Пиво импорт"), new("127", "Пиво Россия"), new("128", "Коктейли"), new("129", "Сок, Вода"),
        new("130", "Чай и кофе"), new("131", "Бакалея"), new("132", "Мясо, рыба"),
        new("133", "Консервация, готовая еда"), new("135", "Молочные продукты, сыр, яйца"),
        new("134", "Фрукты, овощи"), new("136", "Замороженная продукция"), new("137", "Кондитерские изделия"),
        new("138", "Снэки"), new("364", "Для детей"), new("141", "Товары для животных"),
        new("142", "Промтовары"), new("139", "Iqos, Lil, Glo, Leme"),
    };

    static readonly Dictionary<string, string> PriceTypes = new()
    {
        ["regular"] = "обычная", ["promo"] = "акция", ["one_price_yellow_to"] = "ВАУ (цена «до»)",
        ["promo_one_price_yellow"] = "жёлтый ценник", ["two_prices_yellow"] = "скидка (было/стало)",
    };

    public static string DefaultFolder => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");

    // Читает bristol_*.json из папки; для каждой категории берётся самый свежий файл.
    public static Dictionary<string, BristolFile> LoadFiles(string folder)
    {
        var found = new Dictionary<string, BristolFile>();
        if (!Directory.Exists(folder)) return found;
        var known = Categories.ToDictionary(c => c.Id, c => c.Title);
        foreach (var path in Directory.GetFiles(folder, "bristol_*.json"))
        {
            try
            {
                using var doc = JsonDocument.Parse(File.ReadAllText(path));
                var d = doc.RootElement;
                if (PJson.Str(d, "source") != "bristol-bookmarklet") continue;
                string cid = PJson.Str(d, "category_id");
                var mtime = File.GetLastWriteTimeUtc(path);
                if (found.TryGetValue(cid, out var old) && old.Mtime >= mtime) continue;
                var prods = d.TryGetProperty("products", out var pa) && pa.ValueKind == JsonValueKind.Array
                    ? pa.EnumerateArray().Select(x => x.Clone()).ToList() : new List<JsonElement>();
                string title = PJson.Str(d, "category_name");
                if (title.Length == 0) title = known.GetValueOrDefault(cid, cid);
                found[cid] = new BristolFile(cid, title, prods.Count, PJson.Str(d, "saved_at"), PJson.Str(d, "city"), path, mtime, prods);
            }
            catch { }
        }
        return found;
    }

    public static List<ParsedRow> Rows(Dictionary<string, BristolFile> found, List<string>? onlyIds)
    {
        var known = Categories.ToDictionary(c => c.Id, c => c.Title);
        var products = new Dictionary<string, ParsedRow>();
        foreach (var (cid, info) in found)
        {
            if (onlyIds != null && !onlyIds.Contains(cid)) continue;
            string title = known.GetValueOrDefault(cid, info.Title);
            foreach (var p in info.Products)
            {
                string pid = PJson.Str(p, "id");
                if (products.TryGetValue(pid, out var row))
                {
                    if (!row.Categories.Contains(title)) row.Categories.Add(title);
                    continue;
                }
                products[pid] = MakeRow(p, title);
            }
        }
        return products.Values.ToList();
    }

    internal static ParsedRow MakeRow(JsonElement p, string title)
    {
        string pid = PJson.Str(p, "id");
        var pr = p.TryGetProperty("prices", out var pp) ? pp : default;
        return new ParsedRow
        {
            Id = pid, Name = PJson.Str(p, "name"), Country = PJson.Str(p, "country"), Categories = { title },
            Type = PJson.Str(pr, "type"),
            Regular = PJson.NumOf(pr, "regular_price"), Promo = PJson.NumOf(pr, "promo_price"),
            PriceTo = PJson.NumOf(pr, "price_to"), Dco = PJson.NumOf(pr, "dco_price"),
            Remnants = PJson.IntOf(p, "remnants"), Shops = PJson.IntOf(p, "shops"),
            Stickers = PJson.Str(p, "stickers"), Url = $"{Base}/product/{pid}",
        };
    }

    // ---- автоматический сбор (экспериментально): настоящий браузер, как для Красного&Белого ----
    const int MaxSteps = 400, StallSteps = 4;          // подгрузок на категорию / подряд без новых = конец

    const string JsState = """
        () => {
          const s = window.$nuxt && window.$nuxt.$store && window.$nuxt.$store.state;
          if (!s) return null;
          const a = (s.anonymous && s.anonymous.anonymous) || {};
          const prods = ((s.products && s.products.products) || []).map(p => ({
            id: p.id, name: p.name, country: p.country_of_origin || '',
            prices: p.prices || {}, remnants: p.remnants_amount, shops: p.shops_count,
            stickers: (p.stickers || []).map(x => x.type).join(','),
          }));
          return { city: a.community ? a.community.name : null, shop: a.selectedShop ? a.selectedShop.name : null, products: prods };
        }
        """;

    const string JsLoadMore = """
        () => {
          const btn = [...document.querySelectorAll('button, a')].find(
            b => /показать ещ|загрузить ещ/i.test(b.textContent || '') && b.offsetParent !== null);
          if (btn) { btn.click(); }
          window.scrollTo(0, document.body.scrollHeight);
          return !!btn;
        }
        """;

    // Заходим с главной, как обычный посетитель.
    static async Task WarmUp(IPage page, Action<string> log)
    {
        try
        {
            await page.GotoAsync(Base + "/", new PageGotoOptions { WaitUntil = WaitUntilState.DOMContentLoaded, Timeout = 45000 });
            await Task.Delay(Random.Shared.Next(2000, 3500));
        }
        catch (PlaywrightException) { log("   главная страница не открылась"); }
    }

    static async Task<bool> OpenCategory(IPage page, string cid, Action<string> log)
    {
        for (int n = 0; n < 3; n++)
        {
            try
            {
                var resp = await page.GotoAsync($"{Base}/category/{cid}", new PageGotoOptions { WaitUntil = WaitUntilState.DOMContentLoaded, Timeout = 60000, Referer = Base + "/" });
                if (resp != null && resp.Status == 403) log("   сайт ответил 403 — доступ запрещён");
                await page.WaitForFunctionAsync("() => window.$nuxt && window.$nuxt.$store", null, new PageWaitForFunctionOptions { Timeout = 40000 });
                return true;
            }
            catch (PlaywrightException)
            {
                log($"   ! таймаут/ошибка ({n + 1}/3): /category/{cid}");
                await Task.Delay(3000);
            }
        }
        await BrowserHost.SaveDebug(page, "bristol", log);
        return false;
    }

    static string? CityOf(JsonElement? st) =>
        st is { ValueKind: JsonValueKind.Object } s && s.TryGetProperty("city", out var c) && c.ValueKind == JsonValueKind.String ? c.GetString() : null;

    internal static async Task EnsureCity(IPage page, string mode, Action<string> log, CancellationToken ct)
    {
        var city = CityOf(await page.EvaluateAsync<JsonElement?>(JsState));
        if (city != null && city.Contains(CityName)) { log($"   город: {city}"); return; }
        if (mode != "show")
            throw new ParseException($"На сайте выбран город «{city}». Запустите с «Показывать окно браузера» и выберите {CityName} в окне сайта (один раз — запомнится).");
        log($"Выберите в окне браузера город {CityName} (и магазин). Жду до 5 минут…");
        var end = DateTime.UtcNow.AddMinutes(5);
        while (DateTime.UtcNow < end && !ct.IsCancellationRequested)
        {
            await Task.Delay(2000);
            try { city = CityOf(await page.EvaluateAsync<JsonElement?>(JsState)); } catch (PlaywrightException) { continue; }
            if (city != null && city.Contains(CityName)) { log($"   город выбран: {city}"); return; }
        }
        throw new ParseException("Город не выбран за 5 минут.");
    }

    internal static async Task<(IPage Page, Func<Task> Close, string Mode)> OpenSite(IPlaywright pw, bool show, string firstCat, Action<string> log)
    {
        IBrowserContext? ctx = null;
        IPage? page = null;
        Func<Task> closer = () => Task.CompletedTask;
        string mode = "";
        // Способы по порядку: обычный Chrome без флагов автоматизации → Chrome от Playwright без признаков автоматизации.
        var attempts = show ? new[] { "cdp-show", "show" } : new[] { "cdp-hidden", "headless", "hidden" };
        foreach (var m in attempts)
        {
            try
            {
                if (m.StartsWith("cdp")) (ctx, page, closer) = await BrowserHost.LaunchCdp(pw, "br_profile_cdp", m == "cdp-show", log);
                else
                {
                    (ctx, page) = await BrowserHost.Launch(pw, "br_profile", m, log, stealth: true);
                    var c0 = ctx;
                    closer = () => c0.CloseAsync();
                }
            }
            catch (ParseException ex) { log(ex.Message); continue; }
            mode = m is "cdp-show" or "show" ? "show" : "hidden";
            log($"Открываю сайт (способ: {m})…");
            await WarmUp(page, log);
            if (await OpenCategory(page, firstCat, log)) break;
            await closer();
            ctx = null;
            log("Не открылось — пробую следующий способ.");
        }
        if (ctx == null || page == null)
            throw new ParseException("Сайт не пускает автоматический браузер (403). Включите «Показывать окно браузера»; если и так не пускает — используйте кнопку для браузера. Отладочные файлы — в " + BrowserHost.DataDir);
        return (page, closer, mode);
    }

    const string JsOpenMenu = """
        () => {
          const b = [...document.querySelectorAll('button, a, div, span')].find(
            e => /^\s*Каталог\s*$/i.test(e.textContent || '') && e.offsetParent !== null);
          if (b) b.click();
          return !!b;
        }
        """;

    const string JsLinks = """
        () => {
          const m = new Map();
          for (const a of document.querySelectorAll('a[href*="/category/"]')) {
            const id = (a.getAttribute('href').match(/\/category\/(\d+)/) || [])[1];
            const t = (a.textContent || '').replace(/\s+/g, ' ').trim();
            if (id && t && !m.has(id)) m.set(id, t);
          }
          return [...m.entries()];
        }
        """;

    // Список категорий с сайта (из меню каталога) — чтобы увидеть новые. Берётся со страницы как есть, без гарантий полноты.
    public static async Task<List<ParseCat>> FetchCategories(bool show, Action<string> log)
    {
        using var pw = await Playwright.CreateAsync();
        var (page, closer, _) = await OpenSite(pw, show, Categories[0].Id, log);
        try
        {
            await WarmUp(page, log);
            try { await page.EvaluateAsync<bool>(JsOpenMenu); } catch (PlaywrightException) { }
            await Task.Delay(1500);
            var arr = await page.EvaluateAsync<JsonElement>(JsLinks);
            var list = new List<ParseCat>();
            foreach (var e in arr.EnumerateArray())
                list.Add(new ParseCat(e[0].GetString() ?? "", e[1].GetString() ?? ""));
            log($"На сайте найдено категорий: {list.Count}");
            return list;
        }
        finally { await closer(); }
    }

    public static async Task<List<ParsedRow>> Scrape(bool show, List<string>? wanted, Action<string> log,
                                                      Action<int, int> progress, CancellationToken ct)
    {
        var known = Categories.ToDictionary(c => c.Id, c => c.Title);
        var cats = wanted == null ? Categories.ToList() : wanted.Select(id => new ParseCat(id, known.GetValueOrDefault(id, id))).ToList();
        if (cats.Count == 0) throw new ParseException("Не выбраны категории.");
        var products = new Dictionary<string, ParsedRow>();
        using var pw = await Playwright.CreateAsync();
        var (page, closer, mode) = await OpenSite(pw, show, cats[0].Id, log);
        try
        {
            await EnsureCity(page, mode, log, ct);
            for (int ci = 0; ci < cats.Count && !ct.IsCancellationRequested; ci++)
            {
                var (cid, title) = cats[ci];
                log($"[{ci + 1}/{cats.Count}] {title}");
                progress(ci, cats.Count);
                if (ci > 0 && !await OpenCategory(page, cid, log)) continue;
                var seen = new HashSet<string>();
                int stall = 0;
                for (int step = 1; step <= MaxSteps && !ct.IsCancellationRequested; step++)
                {
                    await Task.Delay(1200);
                    var st = await page.EvaluateAsync<JsonElement?>(JsState);
                    int added = 0;
                    if (st is { ValueKind: JsonValueKind.Object } s && s.TryGetProperty("products", out var arr) && arr.ValueKind == JsonValueKind.Array)
                        foreach (var p in arr.EnumerateArray())
                        {
                            string pid = PJson.Str(p, "id");
                            if (!seen.Add(pid)) continue;
                            added++;
                            if (products.TryGetValue(pid, out var row)) { if (!row.Categories.Contains(title)) row.Categories.Add(title); }
                            else products[pid] = MakeRow(p.Clone(), title);
                        }
                    if (step == 1 && seen.Count == 0) { log("   нет товаров"); break; }
                    stall = added > 0 ? 0 : stall + 1;
                    if (added > 0) log($"   +{added} (в категории {seen.Count}, всего {products.Count})");
                    if (stall >= StallSteps) break;
                    await page.EvaluateAsync<bool>(JsLoadMore);
                    try { await Task.Delay(Random.Shared.Next(1000, 2000), ct); } catch (OperationCanceledException) { }
                }
            }
            progress(cats.Count, cats.Count);
        }
        finally { await closer(); }
        return products.Values.ToList();
    }

    public static byte[] Excel(List<ParsedRow> rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Цены");
        string[] head = { "ID", "Категория", "Наименование", "Страна", "Тип цены", "Обычная, ₽", "Акция, ₽", "Цена «до» (ВАУ), ₽",
                          "Цена «2 по…», ₽", "Итоговая, ₽", "Остаток", "Магазинов", "Стикеры", "Ссылка" };
        for (int c = 0; c < head.Length; c++) ws.Cell(1, c + 1).Value = head[c];
        int r = 1;
        foreach (var x in rows.OrderBy(x => x.Categories[0], StringComparer.Ordinal).ThenBy(x => x.Name, StringComparer.Ordinal))
        {
            r++;
            if (double.TryParse(x.Id, NumberStyles.Any, CultureInfo.InvariantCulture, out var idn)) ws.Cell(r, 1).Value = idn; else ws.Cell(r, 1).Value = x.Id;
            ws.Cell(r, 2).Value = string.Join(", ", x.Categories);
            ws.Cell(r, 3).Value = x.Name;
            ws.Cell(r, 4).Value = x.Country;
            ws.Cell(r, 5).Value = PriceTypes.GetValueOrDefault(x.Type, x.Type);
            if (x.Regular is decimal a) ws.Cell(r, 6).Value = (double)a;
            if (x.Promo is decimal b) ws.Cell(r, 7).Value = (double)b;
            if (x.PriceTo is decimal c2) ws.Cell(r, 8).Value = (double)c2;
            if (x.Dco is decimal d) ws.Cell(r, 9).Value = (double)d;
            if ((x.Promo ?? x.Regular ?? x.PriceTo ?? x.Dco) is decimal fin) ws.Cell(r, 10).Value = (double)fin;
            if (x.Remnants is int rm) ws.Cell(r, 11).Value = rm;
            if (x.Shops is int sh) ws.Cell(r, 12).Value = sh;
            ws.Cell(r, 13).Value = x.Stickers;
            ws.Cell(r, 14).Value = x.Url;
        }
        KbParser.Style(ws, XLColor.FromHtml("#E31E23"), new double[] { 9, 24, 60, 14, 22, 11, 11, 13, 12, 11, 9, 10, 18, 34 },
                       new[] { 6, 7, 8, 9, 10 }, r);

        var info = wb.AddWorksheet("Инфо");
        var lines = new[]
        {
            ("Сеть", "Бристоль"), ("Город", CityName), ("Дата выгрузки", DateTime.Now.ToString("dd.MM.yyyy HH:mm")),
            ("Товаров", rows.Count.ToString()),
            ("Цена «до» (ВАУ)", "Сайт показывает «ВАУ» вместо цены; в данных страницы есть верхняя граница — «до N ₽»."),
            ("Итоговая", "Акционная, иначе обычная, иначе «до», иначе «2 по…»."),
        };
        for (int i = 0; i < lines.Length; i++) { info.Cell(i + 1, 1).Value = lines[i].Item1; info.Cell(i + 1, 2).Value = lines[i].Item2; }
        info.Column(1).Width = 18; info.Column(2).Width = 90;
        return KbParser.Save(wb);
    }

    // Кнопка для браузера: вшитая страница bookmarklet.html → во временную папку и в браузер.
    public static string ExtractBookmarklet()
    {
        var path = Path.Combine(Path.GetTempPath(), "PriceTagOcr-bookmarklet.html");
        using var s = typeof(BristolParser).Assembly.GetManifestResourceStream("bookmarklet.html")
                      ?? throw new ParseException("Страница кнопки не найдена в программе.");
        using var f = File.Create(path);
        s.CopyTo(f);
        return path;
    }
}

// ---------- запуск: общий для окна и сервера ----------
static class ParserRunner
{
    public static readonly SemaphoreSlim Gate = new(1, 1);     // один сбор за раз на этом ПК

    // folder — папка с bristol_*.json (для Бристоля). Возвращает Excel и итоговую строку.
    public static async Task<(byte[] Xlsx, string Summary)> Run(ParseOptions o, string? folder, Action<string> log,
                                                                Action<int, int> progress, CancellationToken ct)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();
        if (o.Network == "bristol")
        {
            var found = BristolParser.LoadFiles(folder ?? BristolParser.DefaultFolder);
            if (found.Count == 0) throw new ParseException("Не найдено файлов bristol_*.json. Соберите категории кнопкой в браузере.");
            foreach (var (_, i) in found.OrderBy(x => x.Key)) log($"  {i.Title}: {i.Count} тов. ({i.City})");
            var rows = BristolParser.Rows(found, o.Categories);
            progress(1, 1);
            return (BristolParser.Excel(rows), $"Бристоль: {rows.Count} товаров из {found.Count} файлов.");
        }
        if (o.Network == "kb-cats")
        {
            var cats = await KbParser.FetchCategories(o.Show, log);
            return (System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(cats), $"Групп на сайте: {cats.Count}");
        }
        if (o.Network == "diag-kb") return await Diag.Kb(o.Show, log);
        if (o.Network == "diag-bristol") return await Diag.Bristol(o.Show, log, ct);
        if (o.Network == "bristol-cats")
        {
            var cats = await BristolParser.FetchCategories(o.Show, log);
            return (System.Text.Json.JsonSerializer.SerializeToUtf8Bytes(cats), $"Категорий на сайте: {cats.Count}");
        }
        if (o.Network == "bristol-auto")
        {
            var br = await BristolParser.Scrape(o.Show, o.Categories, log, progress, ct);
            string bnote = ct.IsCancellationRequested ? " (остановлено — сохранено собранное)" : "";
            return (BristolParser.Excel(br), $"Бристоль (авто): {br.Count} товаров за {sw.Elapsed.TotalMinutes:0.0} мин{bnote}.");
        }
        var kb = await KbParser.Scrape(o.Show, o.Categories, o.Threads, log, progress, ct);
        string note = ct.IsCancellationRequested ? " (остановлено — сохранено собранное)" : "";
        return (KbParser.Excel(kb), $"Красное&Белое: {kb.Count} товаров за {sw.Elapsed.TotalMinutes:0.0} мин{note}.");
    }
}
