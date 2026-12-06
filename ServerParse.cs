using System.Text.Json;

// Серверная часть вкладки «Парсер сетей»: задание «parse» (zip: options.json и, для Бристоля, bristol/*.json).
// Статус и результат — теми же запросами, что у остальных заданий: job/{id} и job/{id}/result; отмена — job/{id}/cancel.
static partial class Server
{
    static readonly Dictionary<string, CancellationTokenSource> parseCts = new();

    static void CancelParse(string id)
    {
        lock (parseCts) if (parseCts.TryGetValue(id, out var c)) c.Cancel();
    }

    static async Task RunParseJob(ServerJob j)
    {
        var cts = new CancellationTokenSource();
        lock (parseCts) parseCts[j.Id] = cts;
        bool gate = false;
        try
        {
            var opts = JsonSerializer.Deserialize<ParseOptions>(await File.ReadAllTextAsync(Path.Combine(j.Dir, "options.json")), Net.Json)
                       ?? new ParseOptions("kb", null, false);
            Info?.Invoke("Сервер: сбор цен сети по заданию с другого ПК…");
            j.Message = "Ждёт очереди: на сервере идёт другой сбор…";
            await ParserRunner.Gate.WaitAsync();
            gate = true;
            j.Message = "Запуск сбора…";
            var (xlsx, summary) = await ParserRunner.Run(opts, Path.Combine(j.Dir, "bristol"),
                line => { j.Message = line.Trim(); },
                (n, t) => { j.Done = n; j.Total = t; Info?.Invoke($"Сервер: сбор цен — категорий {n}/{t}"); },
                cts.Token);
            j.Result = xlsx;
            j.Message = summary;
            j.State = "done";
            Info?.Invoke("Сервер: сбор цен выполнен");
        }
        catch (Exception ex)
        {
            MainForm.LogError("сервер: парсер сетей " + j.Id, ex);
            j.State = "error"; j.Message = ex is ParseException ? ex.Message : ex.GetBaseException().Message;
            Info?.Invoke("Сервер: ошибка сбора цен — " + j.Message);
        }
        finally
        {
            if (gate) ParserRunner.Gate.Release();
            lock (parseCts) parseCts.Remove(j.Id);
            try { Directory.Delete(j.Dir, true); } catch { }
        }
    }
}
