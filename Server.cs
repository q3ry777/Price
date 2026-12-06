using System.IO.Compression;
using System.Net;
using System.Net.NetworkInformation;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;

// ---------- обмен клиент ↔ сервер ----------
// Клиент упаковывает шаблон и фото в zip и отправляет на сервер. Сервер распознаёт (Paddle + нейросеть),
// сопоставляет с Лист2, отдаёт клиенту сомнительные ценники на проверку, по решениям записывает Excel.
// Справочник и история цен — на сервере, общие для всех клиентов. Простой HTTP на TcpListener:
// не нужны права администратора, регистрация URL и ASP.NET.
// Keys: имя фото в задании → сеть (если фото из папки конкретной сети).
record JobOptions(int Mode, bool Todo, bool Pics, bool Review, Dictionary<string, string>? Keys = null);
record JobStatus(string State, int Done, int Total, string Message);
record ReviewDto(int Idx, string Chain, int Col, Row Tag, string Status, int ListRow, string ListName, double Score,
                 string Reason, string Source, List<string>? Cands, bool Anomaly);
record ReviewPack(List<ReviewDto> Items, List<string> Products);
record Decision(int Idx, string? Choice, decimal? Price, bool Remember);
record DecisionPack(bool Cancel, List<Decision> Decisions);

static class Net
{
    public const int DefaultPort = 5080;
    public static readonly JsonSerializerOptions Json = new() { PropertyNameCaseInsensitive = true };

    public static string Key(string s) => s.Trim();

    // Адреса этого ПК в локальной сети (для подсказки, что вписать на клиенте).
    public static List<string> LocalIPs() =>
        NetworkInterface.GetAllNetworkInterfaces()
            .Where(n => n.OperationalStatus == OperationalStatus.Up && n.NetworkInterfaceType != NetworkInterfaceType.Loopback)
            .SelectMany(n => n.GetIPProperties().UnicastAddresses)
            .Where(a => a.Address.AddressFamily == AddressFamily.InterNetwork && !a.Address.ToString().StartsWith("169.254."))
            .Select(a => a.Address.ToString()).Distinct().ToList();
}

sealed class ServerJob
{
    public string Id = Guid.NewGuid().ToString("N")[..12];
    public string State = "running"; // running → matching → review → finishing → done | error | cancelled
    public int Done, Total;
    public string Message = "";
    public string Dir = "";
    public List<Item>? Review;
    public Prepared? Prep;
    public readonly TaskCompletionSource<DecisionPack?> Decide = new(TaskCreationOptions.RunContinuationsAsynchronously);
    public byte[]? Result;
    public JobStatus Status() => new(State, Done, Total, Message);
}

static partial class Server
{
    static TcpListener? listener;
    static CancellationTokenSource? cts;
    static ServerJob? job;
    static readonly object JobLock = new();
    public static string Key = "";
    public static volatile string? VlmModel;          // нейросеть сервера (из его настроек) или null
    public static event Action<string>? Info;         // строка состояния для окна сервера
    public static bool Running => listener != null;

    public static void Start(int port, string key)
    {
        Stop();
        Key = key;
        cts = new CancellationTokenSource();
        listener = new TcpListener(IPAddress.Any, port);
        listener.Start();
        var token = cts.Token;
        _ = Task.Run(async () =>
        {
            while (!token.IsCancellationRequested)
            {
                TcpClient c;
                try { c = await listener.AcceptTcpClientAsync(token); }
                catch { break; }
                _ = Task.Run(() => Handle(c));
            }
        });
    }

    public static void Stop()
    {
        try { cts?.Cancel(); listener?.Stop(); } catch { }
        listener = null;
    }

    // ---------- HTTP ----------
    sealed class Req
    {
        public string Method = "", Path = "";
        public Dictionary<string, string> H = new(StringComparer.OrdinalIgnoreCase);
        public byte[] Body = Array.Empty<byte>();
        public string? BodyFile;
    }

    static async Task Handle(TcpClient c)
    {
        using (c)
        {
            c.ReceiveTimeout = c.SendTimeout = 600_000;
            var s = c.GetStream();
            Req? req = null;
            try
            {
                req = await Read(s);
                if (req == null) return;
                await Route(s, req);
            }
            catch (Exception ex)
            {
                try { await Send(s, 500, "text/plain", Encoding.UTF8.GetBytes(ex.Message)); } catch { }
            }
            finally { if (req?.BodyFile != null) try { File.Delete(req.BodyFile); } catch { } }
        }
    }

    static async Task<Req?> Read(NetworkStream s)
    {
        var buf = new byte[65536];
        var head = new MemoryStream();
        int end = -1;
        while (end < 0)
        {
            int n = await s.ReadAsync(buf);
            if (n == 0) return null;
            head.Write(buf, 0, n);
            end = IndexOf(head.GetBuffer(), (int)head.Length, "\r\n\r\n"u8);
            if (end < 0 && head.Length > 64 * 1024) return null;
        }
        var lines = Encoding.UTF8.GetString(head.GetBuffer(), 0, end).Split("\r\n");
        var first = lines[0].Split(' ');
        if (first.Length < 2) return null;
        var r = new Req { Method = first[0], Path = first[1] };
        foreach (var l in lines.Skip(1))
        {
            int k = l.IndexOf(':');
            if (k > 0) r.H[l[..k].Trim()] = l[(k + 1)..].Trim();
        }
        long len = r.H.TryGetValue("Content-Length", out var cl) && long.TryParse(cl, out var v) ? v : 0;
        int start = end + 4, have = (int)head.Length - start;
        // большое тело (zip с фото) — во временный файл, маленькое — в память
        Stream dst;
        if (len > 8 * 1024 * 1024)
        {
            r.BodyFile = Path.Combine(Path.GetTempPath(), "PriceTagOcr-upload-" + Guid.NewGuid().ToString("N") + ".zip");
            dst = File.Create(r.BodyFile);
        }
        else dst = new MemoryStream();
        using (dst)
        {
            long got = Math.Min(have, len);
            dst.Write(head.GetBuffer(), start, (int)got);
            while (got < len)
            {
                int n = await s.ReadAsync(buf.AsMemory(0, (int)Math.Min(buf.Length, len - got)));
                if (n == 0) throw new IOException("Соединение прервано при передаче");
                await dst.WriteAsync(buf.AsMemory(0, n));
                got += n;
            }
            if (dst is MemoryStream ms) r.Body = ms.ToArray();
        }
        return r;
    }

    static int IndexOf(byte[] a, int len, ReadOnlySpan<byte> pat)
    {
        int i = a.AsSpan(0, len).IndexOf(pat);
        return i;
    }

    static async Task Send(NetworkStream s, int code, string type, byte[] body)
    {
        string reason = code switch { 200 => "OK", 400 => "Bad Request", 401 => "Unauthorized", 404 => "Not Found", 409 => "Conflict", _ => "Error" };
        var head = $"HTTP/1.1 {code} {reason}\r\nContent-Type: {type}\r\nContent-Length: {body.Length}\r\nConnection: close\r\n\r\n";
        await s.WriteAsync(Encoding.ASCII.GetBytes(head));
        await s.WriteAsync(body);
        await s.FlushAsync();
    }

    static Task SendJson(NetworkStream s, object o, int code = 200) =>
        Send(s, code, "application/json; charset=utf-8", JsonSerializer.SerializeToUtf8Bytes(o, Net.Json));

    static Task SendText(NetworkStream s, int code, string text) =>
        Send(s, code, "text/plain; charset=utf-8", Encoding.UTF8.GetBytes(text));

    static async Task Route(NetworkStream s, Req r)
    {
        if (!r.H.TryGetValue("X-Key", out var key) || Uri.UnescapeDataString(key) != Key)
        { await SendText(s, 401, "Неверный ключ доступа"); return; }

        var parts = r.Path.Split('?')[0].Trim('/').Split('/');
        if (r.Method == "GET" && parts is ["ping"])
        {
            ServerJob? cj;
            lock (JobLock) cj = job;
            bool busy = cj != null && cj.State is "running" or "matching" or "finishing" or "review";
            await SendJson(s, new { ok = true, version = Updater.Current.ToString(3), vlm = VlmModel ?? "",
                                    busy, state = busy ? cj!.State : "", done = cj?.Done ?? 0, total = cj?.Total ?? 0,
                                    host = Environment.MachineName });
            return;
        }

        // выгрузка нейросети сервера из видеопамяти (по кнопке на клиенте)
        if (r.Method == "POST" && parts is ["vlm", "unload"])
        {
            bool busy;
            lock (JobLock) busy = job != null && job.State is "running" or "matching" or "finishing";
            if (busy) { await SendText(s, 409, "Сервер сейчас обрабатывает задание — нейросеть нужна, выгрузка после окончания."); return; }
            string msg;
            try
            {
                int n = await Vlm.UnloadAll();
                await Task.Delay(1500);
                var left = await Vlm.Loaded();
                msg = left.Count > 0 ? "Не удалось выгрузить: " + string.Join(", ", left)
                    : n > 0 ? "Нейросеть на сервере выгружена, видеопамять освобождена" : "Нейросеть на сервере не была загружена";
            }
            catch { msg = "Ollama на сервере не запущена — нейросеть не занимает память"; }
            Info?.Invoke("Сервер: " + msg + " (по запросу клиента)");
            await SendJson(s, new { message = msg });
            return;
        }

        // job — распознавание фото в Excel; check — проверка цен по ссылкам из файла
        if (r.Method == "POST" && parts is ["job"] or ["check"] or ["parse"])
        {
            if (r.BodyFile == null && r.Body.Length == 0) { await SendText(s, 400, "Пустое задание"); return; }
            string? busy = null;
            lock (JobLock)
            {
                if (job != null && job.State is "running" or "matching" or "finishing")
                    busy = $"Сервер занят: идёт обработка другого задания ({job.Done}/{job.Total} фото)";
                else job?.Decide.TrySetResult(null); // брошенная проверка прошлого задания — отменяется
            }
            if (busy != null) { await SendText(s, 409, busy); return; }
            var j = new ServerJob();
            j.Dir = Path.Combine(Path.GetTempPath(), "PriceTagOcr-server", j.Id);
            Directory.CreateDirectory(j.Dir);
            var zipPath = r.BodyFile ?? Path.Combine(j.Dir, "upload.zip");
            if (r.BodyFile == null) await File.WriteAllBytesAsync(zipPath, r.Body);
            ZipFile.ExtractToDirectory(zipPath, j.Dir, true);
            lock (JobLock) job = j;
            _ = Task.Run(() => parts[0] switch { "check" => RunCheckJob(j), "parse" => RunParseJob(j), _ => RunJob(j) });
            await SendJson(s, new { id = j.Id });
            return;
        }

        ServerJob? cur;
        lock (JobLock) cur = job;
        if (parts.Length < 2 || parts[0] != "job" || cur == null || cur.Id != parts[1])
        { await SendText(s, 404, "Задание не найдено (сервер перезапускался?)"); return; }

        if (r.Method == "GET" && parts.Length == 2) { await SendJson(s, cur.Status()); return; }

        if (r.Method == "GET" && parts is [_, _, "review"])
        {
            if (cur.State != "review" || cur.Review == null || cur.Prep == null) { await SendText(s, 409, "Задание не ждёт проверки"); return; }
            var items = cur.Review.Select((it, i) => new ReviewDto(i, it.Chain.Name, it.Chain.Col, it.Tag, it.M.Status, it.M.ListRow,
                it.M.ListName, it.M.Score, it.M.Reason, it.M.Source, it.M.Cands, it.Anomaly)).ToList();
            await SendJson(s, new ReviewPack(items, cur.Prep.List.Select(x => x.Name).ToList()));
            return;
        }

        if (r.Method == "POST" && parts is [_, _, "decisions"])
        {
            var pack = JsonSerializer.Deserialize<DecisionPack>(r.Body, Net.Json);
            if (cur.State != "review" || pack == null) { await SendText(s, 409, "Задание не ждёт проверки"); return; }
            cur.Decide.TrySetResult(pack);
            await SendJson(s, new { ok = true });
            return;
        }

        if (r.Method == "POST" && parts is [_, _, "cancel"])
        {
            CancelParse(cur.Id);
            await SendJson(s, new { ok = true });
            return;
        }

        if (r.Method == "GET" && parts is [_, _, "result"])
        {
            if (cur.State != "done" || cur.Result == null) { await SendText(s, 409, "Результат ещё не готов"); return; }
            await Send(s, 200, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", cur.Result);
            return;
        }
        await SendText(s, 404, "Неизвестный запрос");
    }

    // ---------- проверка цен по ссылкам (фото скачивает сервер) ----------
    static async Task RunCheckJob(ServerJob j)
    {
        bool gate = false;
        try
        {
            var opts = JsonSerializer.Deserialize<JobOptions>(await File.ReadAllTextAsync(Path.Combine(j.Dir, "options.json")), Net.Json)
                       ?? new JobOptions(1, false, false, false);
            Info?.Invoke("Сервер: проверка цен с другого ПК, ожидание очереди…");
            j.Message = "Ждёт очереди: на сервере идёт другая обработка…";
            await Pipeline.Gate.WaitAsync();
            gate = true;
            string? model = VlmModel, vlmNote = "";
            if (model != null)
            {
                j.Message = "Загрузка нейросети…";
                var problem = await Pipeline.PrepareVlm(model);
                if (problem != null) { vlmNote = " Нейросеть сервера недоступна: " + problem; model = null; }
            }
            j.Message = "Проверка цен по ссылкам…";
            var outPath = Path.Combine(j.Dir, "result.xlsx");
            var sum = await PriceCheck.Run(Path.Combine(j.Dir, "check.xlsx"), outPath, (OcrMode)opts.Mode, model, (n, t) =>
            {
                j.Done = n; j.Total = t;
                Info?.Invoke($"Сервер: проверка цен с другого ПК — {n}/{t}");
            });
            j.Result = await File.ReadAllBytesAsync(outPath);
            j.Message = sum + vlmNote;
            j.State = "done";
            Info?.Invoke("Сервер: проверка цен выполнена");
        }
        catch (Exception ex)
        {
            MainForm.LogError("сервер: проверка цен " + j.Id, ex);
            j.State = "error"; j.Message = ex.GetBaseException().Message;
            Info?.Invoke("Сервер: ошибка проверки цен — " + j.Message);
        }
        finally
        {
            if (gate) Pipeline.Gate.Release();
            try { Directory.Delete(j.Dir, true); } catch { }
        }
    }

    // ---------- обработка задания ----------
    static async Task RunJob(ServerJob j)
    {
        Prepared? prep = null;
        bool gate = false;
        try
        {
            var opts = JsonSerializer.Deserialize<JobOptions>(await File.ReadAllTextAsync(Path.Combine(j.Dir, "options.json")), Net.Json)
                       ?? new JobOptions(1, true, true, true);
            var tpl = Path.Combine(j.Dir, "template.xlsx");
            var files = Pipeline.FindPhotos(Path.Combine(j.Dir, "photos"), null).Files
                .Select(f => new Photo(f, opts.Keys?.GetValueOrDefault(Path.GetFileName(f)))).ToList();
            j.Total = files.Count;
            Info?.Invoke($"Сервер: задание с другого ПК — {files.Count} фото, ожидание очереди…");
            j.Message = "Ждёт очереди: на сервере идёт другая обработка…";
            await Pipeline.Gate.WaitAsync();
            gate = true;

            string? model = VlmModel, vlmNote = "";
            if (model != null)
            {
                j.Message = "Загрузка нейросети…";
                var problem = await Pipeline.PrepareVlm(model);
                if (problem != null) { vlmNote = " Нейросеть сервера недоступна: " + problem; model = null; }
            }
            j.Message = "Распознавание…";
            var rec = await Pipeline.Recognize(files, (OcrMode)opts.Mode, model, n =>
            {
                j.Done = n;
                Info?.Invoke($"Сервер: задание с другого ПК — {n}/{files.Count} фото");
            });

            j.State = "matching"; j.Message = "Сопоставление с Лист2…";
            prep = Pipeline.Prepare(tpl, rec.All);
            j.Prep = prep;
            var review = Pipeline.ReviewList(prep);
            if (opts.Review && review.Count > 0)
            {
                j.Review = review;
                j.State = "review"; j.Message = $"Ждёт проверки: {review.Count} ценников";
                Info?.Invoke("Сервер: задание ждёт проверки на клиенте");
                var wait = await Task.WhenAny(j.Decide.Task, Task.Delay(TimeSpan.FromHours(3)));
                var pack = wait == j.Decide.Task ? j.Decide.Task.Result : null;
                if (pack == null || pack.Cancel)
                {
                    j.State = "cancelled"; j.Message = "Отменено";
                    Info?.Invoke("Сервер: задание отменено");
                    return;
                }
                foreach (var d in pack.Decisions.Where(d => d.Idx >= 0 && d.Idx < review.Count))
                {
                    review[d.Idx].UserChoice = d.Choice;
                    review[d.Idx].UserPrice = d.Price;
                    review[d.Idx].Remember = d.Remember;
                }
            }
            j.State = "finishing"; j.Message = "Сохранение…";
            var outPath = Path.Combine(j.Dir, "result.xlsx");
            var summary = Pipeline.Finish(prep, opts.Todo, opts.Pics, outPath);
            j.Result = await File.ReadAllBytesAsync(outPath);
            j.Message = summary + Pipeline.VlmInfo(model, rec) + vlmNote;
            j.State = "done";
            Info?.Invoke($"Сервер: задание выполнено ({files.Count} фото)");
        }
        catch (Exception ex)
        {
            MainForm.LogError("сервер: задание " + j.Id, ex);
            j.State = "error"; j.Message = ex.GetBaseException().Message;
            Info?.Invoke("Сервер: ошибка задания — " + j.Message);
        }
        finally
        {
            prep?.Dispose();
            j.Prep = null;
            if (gate) Pipeline.Gate.Release();
            try { Directory.Delete(j.Dir, true); } catch { }
        }
    }
}

// ---------- клиент ----------
static class Client
{
    // Проверка связи: что ответил сервер или почему не ответил — понятным текстом.
    public static async Task<(bool Ok, string Text)> Test(string server, string key)
    {
        if (string.IsNullOrWhiteSpace(server)) return (false, "Укажите IP сервера.");
        HttpClient http;
        try { http = Make(server, key); } catch { return (false, "Неверный адрес сервера: " + server); }
        using (http)
        {
            http.Timeout = TimeSpan.FromSeconds(6);
            var sw = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                var r = await http.GetAsync("ping");
                if (r.StatusCode == HttpStatusCode.Unauthorized) return (false, $"Сервер {http.BaseAddress} отвечает, но ключ неверный.");
                var t = await Text(r);
                var j = JsonDocument.Parse(t).RootElement;
                string vlm = j.TryGetProperty("vlm", out var v) && v.GetString() is { Length: > 0 } vs ? vs : "выключена";
                string host = j.TryGetProperty("host", out var h) ? h.GetString() ?? "" : "";
                string ver = j.TryGetProperty("version", out var vv) ? vv.GetString() ?? "" : "";
                bool busy = j.TryGetProperty("busy", out var b) && b.GetBoolean();
                string state = busy ? $"занят: {j.GetProperty("done").GetInt32()}/{j.GetProperty("total").GetInt32()} фото" : "свободен";
                string warn = ver.Length > 0 && ver != Updater.Current.ToString(3) ? $"\nВерсии отличаются: сервер {ver}, здесь {Updater.Current.ToString(3)} — лучше обновить оба." : "";
                return (true, $"Связь есть ({sw.ElapsedMilliseconds} мс). Сервер {host}, версия {ver}, {state}.\nНейросеть на сервере: {vlm}.{warn}");
            }
            catch (TaskCanceledException)
            {
                return (false, $"Сервер {http.BaseAddress} не ответил за 6 секунд.\nПроверьте IP, что на сервере выбран режим «Сервер для других ПК» и брандмауэр разрешает порт {Net.DefaultPort}.");
            }
            catch (HttpRequestException ex)
            {
                return (false, $"Не удалось подключиться к {http.BaseAddress}: {ex.Message}\n" +
                               $"Проверьте IP, что программа на сервере запущена в режиме «Сервер для других ПК» и брандмауэр разрешает порт {Net.DefaultPort}.");
            }
            catch (Exception ex) { return (false, "Ошибка проверки: " + ex.Message); }
        }
    }

    public static HttpClient Make(string server, string key)
    {
        var s = server.Trim();
        if (!s.StartsWith("http", StringComparison.OrdinalIgnoreCase)) s = "http://" + s;
        var u = new Uri(s);
        if (u.IsDefaultPort) u = new UriBuilder(u) { Port = Net.DefaultPort }.Uri;
        var h = new HttpClient { BaseAddress = u, Timeout = TimeSpan.FromMinutes(30) };
        h.DefaultRequestHeaders.Add("X-Key", Uri.EscapeDataString(key.Trim()));
        return h;
    }

    public static async Task<string> Text(HttpResponseMessage r)
    {
        var t = await r.Content.ReadAsStringAsync();
        if (!r.IsSuccessStatusCode) throw new Exception($"Сервер: {(int)r.StatusCode} {t}");
        return t;
    }

    // Пакет задания: шаблон, параметры, фото (jpg не сжимаем — бесполезно и медленно).
    // Одинаковые имена из разных папок сетей получают приставку. Возвращает zip и «имя в задании → локальный файл».
    public static (string Zip, Dictionary<string, string> Local) Pack(string tpl, List<Photo> photos, JobOptions o)
    {
        var local = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var keys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in photos)
        {
            string name = Path.GetFileName(p.Path);
            for (int i = 2; local.ContainsKey(name); i++) name = $"{i}_{Path.GetFileName(p.Path)}";
            local[name] = p.Path;
            if (p.Key != null) keys[name] = p.Key;
        }
        o = o with { Keys = keys.Count > 0 ? keys : null };
        var zip = Path.Combine(Path.GetTempPath(), "PriceTagOcr-job-" + Guid.NewGuid().ToString("N") + ".zip");
        using var z = ZipFile.Open(zip, ZipArchiveMode.Create);
        using (var fs = new FileStream(tpl, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var e = z.CreateEntry("template.xlsx", CompressionLevel.Fastest).Open()) fs.CopyTo(e);
        using (var w = new StreamWriter(z.CreateEntry("options.json").Open())) w.Write(JsonSerializer.Serialize(o));
        foreach (var (name, path) in local) z.CreateEntryFromFile(path, "photos/" + name, CompressionLevel.NoCompression);
        return (zip, local);
    }

    // Пакет проверки цен: файл и режим точности.
    public static string PackCheck(string xlsx, JobOptions o)
    {
        var zip = Path.Combine(Path.GetTempPath(), "PriceTagOcr-check-" + Guid.NewGuid().ToString("N") + ".zip");
        using var z = ZipFile.Open(zip, ZipArchiveMode.Create);
        using (var fs = new FileStream(xlsx, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var e = z.CreateEntry("check.xlsx", CompressionLevel.Fastest).Open()) fs.CopyTo(e);
        using (var w = new StreamWriter(z.CreateEntry("options.json").Open())) w.Write(JsonSerializer.Serialize(o));
        return zip;
    }

    // Строки проверки с сервера → Item для обычного окна проверки; фото берутся локальные (те же, что отправлены).
    public static List<Item> ToItems(ReviewPack p, Dictionary<string, string> local) =>
        p.Items.Select(d =>
        {
            var tag = d.Tag with { FullPath = local.GetValueOrDefault(d.Tag.File) };
            return new Item
            {
                Chain = new Chain(d.Chain, d.Col), Tag = tag, Anomaly = d.Anomaly,
                M = new MatchResult(tag, d.ListRow, d.ListName, d.Score, d.Status, d.Reason, d.Source, d.Cands)
            };
        }).ToList();
}
