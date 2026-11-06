using System.Globalization;
using ClosedXML.Excel;

// Проверка цен по ссылкам: в файле-выгрузке у каждой сети блок столбцов «Цена рег.» … «ссылка на фото».
// По каждой заполненной паре фото скачивается, цена на ценнике читается по правилам программы
// (новая, не зачёркнутая, розничная, без карты, со скидкой) и сравнивается до копейки.
// Ошибка (не совпало / не прочитано / ссылка не открылась) — пара ячеек заливается голубым. Больше в файле ничего не меняется.
record CheckPair(int Row, int PriceCol, int LinkCol, string Chain, decimal Price, string Url, string Name);

enum CheckStatus { Ok, Mismatch, Unread, LinkFail }

record CheckResult(CheckPair Pair, CheckStatus Status, decimal? Found);

static class PriceCheck
{
    public static readonly XLColor ErrorFill = XLColor.FromHtml("#00B0F0");

    // Пары по заголовкам: строка заголовков — та, где есть «ссылка на фото»; над ней — названия сетей.
    public static (IXLWorksheet Sheet, List<CheckPair> Pairs) FindPairs(XLWorkbook wb)
    {
        foreach (var ws in wb.Worksheets)
        {
            int lastCol = ws.LastColumnUsed()?.ColumnNumber() ?? 0;
            int hr = 0;
            for (int r = 1; r <= 5 && hr == 0; r++)
                for (int c = 1; c <= lastCol; c++)
                    if (H(ws, r, c).Contains("ссылка")) { hr = r; break; }
            if (hr == 0) continue;

            var priceCols = Enumerable.Range(1, lastCol).Where(c => H(ws, hr, c).Contains("цена рег")).ToList();
            var linkCols = Enumerable.Range(1, lastCol).Where(c => H(ws, hr, c).Contains("ссылка")).ToList();
            int nameCol = Enumerable.Range(1, lastCol).FirstOrDefault(c => H(ws, hr, c).Contains("наименование товара конкурента"));
            if (nameCol == 0) nameCol = Enumerable.Range(1, lastCol).FirstOrDefault(c => H(ws, hr, c).Contains("наименование"));
            int lastRow = ws.LastRowUsed()?.RowNumber() ?? hr;

            var pairs = new List<CheckPair>();
            for (int i = 0; i < priceCols.Count; i++)
            {
                int p = priceCols[i];
                int next = i + 1 < priceCols.Count ? priceCols[i + 1] : int.MaxValue;
                int l = linkCols.FirstOrDefault(x => x > p && x < next);
                if (l == 0) continue;
                string chain = hr > 1 ? ws.Cell(hr - 1, p).GetString().Trim() : "";
                for (int r = hr + 1; r <= lastRow; r++)
                {
                    var pc = ws.Cell(r, p);
                    var url = ws.Cell(r, l).GetString().Trim();
                    if (url.Length == 0 || pc.IsEmpty()) continue;
                    if (!TryPrice(pc, out var price)) continue;
                    pairs.Add(new CheckPair(r, p, l, chain, price, url, nameCol > 0 ? ws.Cell(r, nameCol).GetString().Trim() : ""));
                }
            }
            if (priceCols.Count > 0) return (ws, pairs);
        }
        throw new Exception("Не нашёл в файле столбцы «Цена рег.» и «ссылка на фото».");
    }

    static string H(IXLWorksheet ws, int r, int c) => ws.Cell(r, c).GetString().Trim().ToLowerInvariant();

    static bool TryPrice(IXLCell c, out decimal price)
    {
        price = 0;
        if (c.DataType == XLDataType.Number) { price = Math.Round((decimal)c.GetDouble(), 2); return true; }
        var s = c.GetString().Replace(" ", "").Replace(' ', ' ').Replace(" ", "").Replace(',', '.');
        if (decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out var v)) { price = Math.Round(v, 2); return true; }
        return false;
    }

    public sealed record Summary(int Total, int Ok, int Mismatch, int Unread, int LinkFail)
    {
        public int Errors => Mismatch + Unread + LinkFail;
        public override string ToString() =>
            $"Проверено пар: {Total}. Совпало: {Ok}. Залито ошибок: {Errors} (не совпало {Mismatch}, не прочитано {Unread}, ссылка не открылась {LinkFail}).";
    }

    // Полный прогон: проверка, заливка ошибок, сохранение копии. inPath — исходный файл (не меняется).
    public static async Task<Summary> Run(string inPath, string outPath, OcrMode mode, string? vlmModel, Action<int, int> progress)
    {
        using var wb = MainForm.OpenShared(inPath);
        var (ws, pairs) = FindPairs(wb);
        var results = await Check(pairs, mode, vlmModel, progress);
        foreach (var r in results.Where(r => r.Status != CheckStatus.Ok))
        {
            ws.Cell(r.Pair.Row, r.Pair.PriceCol).Style.Fill.BackgroundColor = ErrorFill;
            ws.Cell(r.Pair.Row, r.Pair.LinkCol).Style.Fill.BackgroundColor = ErrorFill;
        }
        wb.SaveAs(outPath);
        return new Summary(results.Count, results.Count(r => r.Status == CheckStatus.Ok), results.Count(r => r.Status == CheckStatus.Mismatch),
                           results.Count(r => r.Status == CheckStatus.Unread), results.Count(r => r.Status == CheckStatus.LinkFail));
    }

    public static async Task<List<CheckResult>> Check(List<CheckPair> pairs, OcrMode mode, string? vlmModel, Action<int, int> progress)
    {
        Ocr.Mode = mode;
        var tmp = Path.Combine(Path.GetTempPath(), "PriceTagOcr-check", Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmp);
        using var http = new HttpClient { Timeout = TimeSpan.FromSeconds(40) };
        http.DefaultRequestHeaders.UserAgent.ParseAdd("PriceTagOcr/" + Updater.Current.ToString(3));
        // одна ссылка может встречаться в нескольких строках — скачиваем и читаем один раз
        var photos = new Dictionary<string, Task<List<TagRow>?>>();
        var download = new SemaphoreSlim(4);
        int vlmFails = 0, done = 0;
        var results = new CheckResult[pairs.Count];
        try
        {
            Task<List<TagRow>?> Read(CheckPair p)
            {
                lock (photos)
                {
                    if (!photos.TryGetValue(p.Url, out var t)) photos[p.Url] = t = Task.Run(() => ReadPhoto(p));
                    return t;
                }
            }

            async Task<List<TagRow>?> ReadPhoto(CheckPair p)
            {
                string file = Path.Combine(tmp, $"{photos.Count:D5}.jpg");
                await download.WaitAsync();
                try
                {
                    byte[]? data = null;
                    for (int attempt = 0; attempt < 3 && data == null; attempt++)
                    {
                        try
                        {
                            using var resp = await http.GetAsync(p.Url);
                            if (resp.IsSuccessStatusCode) data = await resp.Content.ReadAsByteArrayAsync();
                            else if ((int)resp.StatusCode is 403 or 404 or 410) break;
                        }
                        catch { await Task.Delay(1000 * (attempt + 1)); }
                    }
                    if (data == null || data.Length < 100) return null; // ссылка не открылась
                    file = Path.Combine(tmp, Guid.NewGuid().ToString("N") + ".jpg");
                    await File.WriteAllBytesAsync(file, data);
                }
                finally { download.Release(); }

                string? key = p.Chain.Length > 0 ? Pipeline.ChainKey(p.Chain) : null;
                List<TagRow> rows;
                try { rows = await Ocr.Recognize(file, key); }
                catch (Exception ex) { MainForm.LogError("проверка цен: " + p.Url, ex); rows = new(); }
                if (vlmModel != null && Volatile.Read(ref vlmFails) < 3)
                {
                    try
                    {
                        var tags = await Vlm.ReadPhoto(vlmModel, file);
                        rows = Vlm.Merge(rows, tags, Path.GetFileName(file), file);
                        Interlocked.Exchange(ref vlmFails, 0);
                    }
                    catch (Exception ex) { MainForm.LogError("проверка цен (нейросеть): " + p.Url, ex); Interlocked.Increment(ref vlmFails); }
                }
                return rows;
            }

            await Parallel.ForEachAsync(Enumerable.Range(0, pairs.Count),
                new ParallelOptions { MaxDegreeOfParallelism = Math.Max(2, Environment.ProcessorCount - 1) },
                async (i, ct) =>
                {
                    var p = pairs[i];
                    var rows = await Read(p);
                    results[i] = rows == null ? new CheckResult(p, CheckStatus.LinkFail, null) : Judge(p, rows);
                    progress(Interlocked.Increment(ref done), pairs.Count);
                });
        }
        finally { try { Directory.Delete(tmp, true); } catch { } }
        return results.ToList();
    }

    // Какой ценник на фото относится к строке: один — он; несколько — по сходству с названием из файла.
    // Если по названию не различить (близкое сходство), из равных предпочитается тот, где цена совпала.
    static CheckResult Judge(CheckPair p, List<TagRow> rows)
    {
        var cands = rows.Select(t => t.Row).Where(r => r.Price != null).ToList();
        if (cands.Count == 0) return new CheckResult(p, CheckStatus.Unread, null);
        Row pick;
        if (cands.Count == 1) pick = cands[0];
        else
        {
            var scored = cands.Select(r => (R: r, S: Vlm.Sim(r.Name, p.Name))).OrderByDescending(x => x.S).ToList();
            double best = scored[0].S;
            var near = scored.Where(x => best - x.S <= 0.1).Select(x => x.R).ToList();
            pick = near.FirstOrDefault(r => r.Price == p.Price) ?? scored[0].R;
        }
        return new CheckResult(p, pick.Price == p.Price ? CheckStatus.Ok : CheckStatus.Mismatch, pick.Price);
    }
}
