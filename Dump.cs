using System.Text.Json;

// Выгрузка сырого OCR, найденных QR и результата разбора по каждому фото — для настройки распознавания.
static class Dump
{
    public static async Task RunAsync(string dir, string outPath)
    {
        var exts = new[] { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp" };
        var files = Directory.EnumerateFiles(dir)
            .Where(f => exts.Contains(Path.GetExtension(f).ToLowerInvariant()))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase).ToList();
        var all = new List<object>();
        foreach (var f in files)
        {
            try
            {
                var words = await Ocr.ReadWords(f);
                var qrs = Qr.Find(f);
                var (key, rows) = Parsers.Auto(words, qrs, Path.GetFileName(f));
                all.Add(new
                {
                    file = Path.GetFileName(f),
                    chain = key,
                    rows = rows.Select(r => new { name = r.Name, price = r.Price, code = r.Code }),
                    qrs = qrs.Select(q => new[] { Math.Round(q.Left), Math.Round(q.Top), Math.Round(q.Right), Math.Round(q.Bottom) }),
                    words = words.Select(w => new { t = w.Text, b = new[] { Math.Round(w.Left), Math.Round(w.Top), Math.Round(w.Right), Math.Round(w.Bottom) } })
                });
            }
            catch (Exception ex) { all.Add(new { file = Path.GetFileName(f), error = ex.ToString() }); }
        }
        await File.WriteAllTextAsync(outPath, JsonSerializer.Serialize(all,
            new JsonSerializerOptions { WriteIndented = false, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }));
    }
}
