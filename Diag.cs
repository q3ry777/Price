using System.Text.Json;
using Microsoft.Playwright;

// Диагностика: сохраняет все поля одного товара (из списка и со страницы товара), чтобы понять, отдаёт ли сайт штрихкод и другие данные.
static class Diag
{
    static readonly JsonSerializerOptions Pretty = new()
    {
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    const string JsKbList = """
        () => {
          const s = window.vmApp && vmApp.$store && vmApp.$store.state;
          const el = document.querySelector('.catalog_product_item[id^="bx_"]');
          return {
            stateKeys: s ? Object.keys(s) : null,
            productsData: s && Array.isArray(s.productsData) ? s.productsData.slice(0, 3) : null,
            itemAttrs: el ? [...el.attributes].map(a => [a.name, a.value.slice(0, 200)]) : null,
            itemHtml: el ? el.outerHTML.slice(0, 4000) : null,
          };
        }
        """;

    const string JsBrList = """
        () => {
          const s = window.$nuxt && window.$nuxt.$store && window.$nuxt.$store.state;
          if (!s) return null;
          const prods = (s.products && s.products.products) || [];
          return { stateKeys: Object.keys(s), productsKeys: s.products ? Object.keys(s.products) : null, count: prods.length, sample: prods.slice(0, 3) };
        }
        """;

    const string JsProduct = """
        () => {
          const out = { url: location.href, title: document.title };
          out.jsonld = [...document.querySelectorAll('script[type="application/ld+json"]')].map(x => (x.textContent || '').slice(0, 6000));
          out.itemprops = [...document.querySelectorAll('[itemprop]')].slice(0, 80)
            .map(e => [e.getAttribute('itemprop'), (e.getAttribute('content') || e.textContent || '').trim().slice(0, 200)]);
          out.labels = [...document.querySelectorAll('body *')]
            .filter(e => e.children.length === 0 && /штрих|ean|gtin|barcode|артикул/i.test(e.textContent || '')).slice(0, 20)
            .map(e => ((e.parentElement || e).textContent || '').replace(/\s+/g, ' ').trim().slice(0, 200));
          const html = document.body ? document.body.innerHTML : '';
          out.digits13 = (html.match(/.{0,60}\b\d{13}\b.{0,40}/g) || []).slice(0, 10);
          const st = (window.vmApp && vmApp.$store && vmApp.$store.state) || (window.$nuxt && window.$nuxt.$store && window.$nuxt.$store.state) || null;
          out.stateKeys = st ? Object.keys(st) : null;
          try { out.state = st ? JSON.stringify(st).slice(0, 20000) : null; } catch (e) { out.state = 'ошибка: ' + e; }
          return out;
        }
        """;

    public static async Task<(byte[] Json, string Summary)> Kb(bool show, Action<string> log)
    {
        using var pw = await Playwright.CreateAsync();
        var (ctx, page) = await KbParser.OpenCatalog(pw, show, log);
        try
        {
            if (!await KbParser.OpenPage(page, KbParser.Base + "/catalog/viski/", log)) throw new ParseException("Каталог не открылся.");
            await Task.Delay(3000);
            var list = await page.EvaluateAsync<JsonElement>(JsKbList);
            var items = (await page.EvaluateAsync<JsonElement>(KbParser.JsItems)).EnumerateArray().ToList();
            string url = items.Count > 0 ? PJson.Str(items[0], "url") : "";
            JsonElement? prod = null;
            if (url.Length > 0)
            {
                log("Открываю страницу товара: " + url);
                await page.GotoAsync(url, new PageGotoOptions { WaitUntil = WaitUntilState.DOMContentLoaded, Timeout = 60000 });
                await Task.Delay(4000);
                prod = await page.EvaluateAsync<JsonElement>(JsProduct);
            }
            var result = new Dictionary<string, object?> { ["site"] = "krasnoeibeloe.ru", ["date"] = DateTime.Now.ToString("s"), ["list"] = list, ["productUrl"] = url, ["productPage"] = prod };
            return (JsonSerializer.SerializeToUtf8Bytes(result, Pretty), "Диагностика Красное&Белое готова.");
        }
        finally { await ctx.CloseAsync(); }
    }

    public static async Task<(byte[] Json, string Summary)> Bristol(bool show, Action<string> log, CancellationToken ct)
    {
        using var pw = await Playwright.CreateAsync();
        var (page, closer, mode) = await BristolParser.OpenSite(pw, show, BristolParser.Categories[0].Id, log);
        try
        {
            await BristolParser.EnsureCity(page, mode, log, ct);
            await Task.Delay(3000);
            var list = await page.EvaluateAsync<JsonElement?>(JsBrList);
            string pid = list is { ValueKind: JsonValueKind.Object } l && l.TryGetProperty("sample", out var sm) && sm.ValueKind == JsonValueKind.Array && sm.GetArrayLength() > 0
                ? PJson.Str(sm[0], "id") : "";
            string url = pid.Length > 0 ? $"{BristolParser.Base}/product/{pid}" : "";
            JsonElement? prod = null;
            if (url.Length > 0)
            {
                log("Открываю страницу товара: " + url);
                await page.GotoAsync(url, new PageGotoOptions { WaitUntil = WaitUntilState.DOMContentLoaded, Timeout = 60000 });
                try { await page.WaitForFunctionAsync("() => window.$nuxt && window.$nuxt.$store", null, new PageWaitForFunctionOptions { Timeout = 30000 }); } catch (PlaywrightException) { }
                await Task.Delay(4000);
                prod = await page.EvaluateAsync<JsonElement>(JsProduct);
            }
            var result = new Dictionary<string, object?> { ["site"] = "bristol.ru", ["date"] = DateTime.Now.ToString("s"), ["list"] = list, ["productUrl"] = url, ["productPage"] = prod };
            return (JsonSerializer.SerializeToUtf8Bytes(result, Pretty), "Диагностика Бристоль готова.");
        }
        finally { await closer(); }
    }
}
