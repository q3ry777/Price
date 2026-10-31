using ClosedXML.Excel;

// Обработка без окна: распознавание фото → сопоставление с Лист2 → (проверка) → запись результата.
// Используется и в обычном режиме, и сервером для заданий с других компьютеров.
sealed class Prepared : IDisposable
{
    public XLWorkbook Wb = null!;
    public List<ChainRows> PerChain = null!;
    public List<(int Row, string Name)> List = null!;
    public List<Item> Items = null!;
    public List<Chain> Chains = null!;
    public int CodeCol;
    public void Dispose() => Wb?.Dispose();
}

static class Pipeline
{
    // Видеокарта и движки одни на программу — одновременно идёт только одна обработка.
    public static readonly SemaphoreSlim Gate = new(1);

    static readonly string[] Exts = { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp" };

    public static (List<string> Files, int Skipped) FindPhotos(string dir, DateTime? from)
    {
        var list = new List<string>();
        int skipped = 0;
        foreach (var f in Directory.EnumerateFiles(dir)
                     .Where(f => Exts.Contains(Path.GetExtension(f).ToLowerInvariant()))
                     .OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
        {
            if (from is DateTime d && MainForm.PhotoDate(f) < d) { skipped++; continue; }
            list.Add(f);
        }
        return (list, skipped);
    }

    // Проверка и загрузка нейросети. null — готова, иначе текст проблемы.
    public static async Task<string?> PrepareVlm(string model)
    {
        var problem = await Vlm.Check(model);
        if (problem != null) return problem;
        try { await Vlm.Warmup(model); return null; }
        catch (Exception ex) { return "Модель не загрузилась: " + ex.Message; }
    }

    public sealed record RecResult(List<TagRow> All, int VlmDone, bool VlmBroken);

    public static async Task<RecResult> Recognize(List<string> files, OcrMode mode, string? vlmModel, Action<int> progress)
    {
        Ocr.Mode = mode;
        var results = new List<TagRow>[files.Count];
        int done = 0, vlmFails = 0, vlmDone = 0;
        await Parallel.ForEachAsync(
            Enumerable.Range(0, files.Count),
            new ParallelOptions { MaxDegreeOfParallelism = Math.Max(2, Environment.ProcessorCount - 1) },
            async (i, ct) =>
            {
                var f = files[i];
                try { results[i] = await Ocr.Recognize(f); }
                catch (Exception ex)
                {
                    var root = ex.GetBaseException();
                    MainForm.LogError(f, ex);
                    results[i] = new List<TagRow> { new("", new Row(Path.GetFileName(f), $"ОШИБКА: {root.GetType().Name}: {root.Message}", null, "")) };
                }
                // нейросеть читает фото целиком; при сбое остаётся результат Paddle, после 3 сбоев подряд — отключается
                if (vlmModel != null && Volatile.Read(ref vlmFails) < 3)
                {
                    try
                    {
                        var tags = await Vlm.ReadPhoto(vlmModel, f);
                        results[i] = Vlm.Merge(results[i], tags, Path.GetFileName(f), f);
                        Interlocked.Exchange(ref vlmFails, 0);
                        Interlocked.Increment(ref vlmDone);
                    }
                    catch (Exception ex) { MainForm.LogError(f + " (нейросеть)", ex); Interlocked.Increment(ref vlmFails); }
                }
                progress(Interlocked.Increment(ref done));
            });
        return new RecResult(results.SelectMany(r => r).ToList(), vlmDone, vlmFails >= 3);
    }

    public static Prepared Prepare(string tpl, List<TagRow> all)
    {
        var p = new Prepared { Wb = MainForm.OpenShared(tpl) };
        try
        {
            var chains = MainForm.ReadChains(p.Wb);
            bool Belongs(TagRow t, Chain c) => t.Key.Length > 0 && c.Name.Contains(t.Key, StringComparison.OrdinalIgnoreCase);
            p.PerChain = chains
                .Select(c => new ChainRows(c, all.Where(t => Belongs(t, c)).Select(t => t.Row).ToList()))
                .Where(cr => cr.Rows.Count > 0).ToList();
            var unknown = all.Where(t => !chains.Any(c => Belongs(t, c))).Select(t => t.Row).ToList();
            if (unknown.Count > 0) p.PerChain.Add(new ChainRows(new Chain("Сеть не определена", 0), unknown));
            var (l, codes, cc) = MainForm.ReadList(p.Wb);
            p.List = l;
            p.CodeCol = cc;
            p.Chains = chains;
            p.Items = MainForm.MatchAll(p.PerChain, p.List, codes);
            MainForm.CheckAnomalies(p.Items, MainForm.ReadExisting(p.Wb, chains, p.List));
            return p;
        }
        catch { p.Dispose(); throw; }
    }

    public static List<Item> ReviewList(Prepared p) => p.Items.Where(MainForm.NeedsReview).ToList();

    // Решения проверки уже в Items (UserChoice/UserPrice/Remember). Возвращает итоговую строку.
    public static string Finish(Prepared p, bool todo, bool pics, string outPath)
    {
        MainForm.ApplyDecisions(p.Items, p.List);
        Dict.Save();
        Thumbs.On = pics;
        MainForm.WriteRaw(p.Wb, p.PerChain);
        var summary = MainForm.WriteResults(p.Wb, p.Items, p.CodeCol, todo ? p.Chains : null, p.List);
        p.Wb.SaveAs(outPath);
        History.Save();
        return summary;
    }

    public static string VlmInfo(string? model, RecResult r) => model == null ? "" : r.VlmBroken
        ? $" Нейросеть отключилась после сбоев (прочитано {r.VlmDone} фото), подробности в error.log."
        : $" Нейросеть: {r.VlmDone} фото.";
}
