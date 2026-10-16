using System.Text.Json;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

static class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        // Служебный режим для проверки распознавания: PriceTagOcr.exe --dump <папка с фото> <результат.json>
        if (args.Length >= 3 && args[0] == "--dump")
        {
            Task.Run(() => Dump.RunAsync(args[1], args[2])).GetAwaiter().GetResult();
            return;
        }
        // Тест локальных нейросетей (Ollama): PriceTagOcr.exe --vlm-test <папка с фото> [--models a,b] [--whole] [--limit N]
        if (args.Length >= 1 && args[0] == "--vlm-test")
        {
            VlmTest.Run(args);
            return;
        }
        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
    }
}

// Рамка ценника на фото (в координатах изображения) — для повторного распознавания и окна проверки.
record Bx(double L, double T, double R, double B);
// Assort — ценник «в ассортименте»; Card — на фото есть цена по карте (отправляется на проверку).
record Row(string File, string Name, decimal? Price, string Code, Bx? Box = null, string? FullPath = null, double AnchorH = 0,
           bool Assort = false, bool Card = false, string Ean = "", bool Doubt = false, string Why = "");
record Chain(string Name, int Col);
record ChainRows(Chain Chain, List<Row> Rows);

class MainForm : Form
{
    static readonly string SettingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr", "settings.json");

    readonly TextBox tbTpl = new() { Dock = DockStyle.Fill, PlaceholderText = "Файл хаммеры.xlsx" };
    readonly TextBox tbIn = new() { Dock = DockStyle.Fill, PlaceholderText = "Папка с фото (все сети вместе)" };
    readonly TextBox tbOut = new() { Dock = DockStyle.Fill, PlaceholderText = "Куда сохранить результат (.xlsx)" };
    readonly Button btnTpl = new() { Text = "Файл хаммеры…", Dock = DockStyle.Fill };
    readonly Button btnIn = new() { Text = "Папка с фото…", Dock = DockStyle.Fill };
    readonly Button btnOut = new() { Text = "Сохранить в…", Dock = DockStyle.Fill };
    readonly Button btnStart = new() { Text = "Старт", Dock = DockStyle.Fill };
    readonly CheckBox chkDate = new() { Text = "Только фото начиная с даты:", AutoSize = true, Anchor = AnchorStyles.Left };
    readonly DateTimePicker dtp = new() { Format = DateTimePickerFormat.Short, Width = 110 };
    readonly CheckBox chkAutoUpd = new() { Text = "Проверять обновления при запуске", AutoSize = true, Checked = true };
    readonly CheckBox chkAutostart = new() { Text = "Запускать вместе с Windows", AutoSize = true };
    readonly CheckBox chkReview = new() { Text = "Проверять сомнительные перед сохранением", AutoSize = true, Checked = true };
    readonly CheckBox chkPics = new() { Text = "Фото ценников в листах результата", AutoSize = true, Checked = true, Anchor = AnchorStyles.Left };
    readonly CheckBox chkTodo = new() { Text = "Лист «Доснять» (товары без цены)", AutoSize = true, Checked = true, Anchor = AnchorStyles.Left };
    readonly ComboBox cbMode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 300 };
    readonly CheckBox chkVlm = new() { Text = "Нейросеть (Ollama):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(30, 3, 3, 3) };
    readonly ComboBox cbVlm = new() { DropDownStyle = ComboBoxStyle.DropDown, Width = 220 };
    readonly Button btnVlmOff = new() { Text = "Выгрузить нейросеть", AutoSize = true, Margin = new Padding(6, 1, 3, 1) };
    readonly TextBox tbToken = new() { Dock = DockStyle.Fill, UseSystemPasswordChar = true,
        PlaceholderText = "Токен GitHub (нужен, только если репозиторий приватный)" };
    readonly Button btnUpd = new() { Text = "Обновления", Dock = DockStyle.Fill };
    readonly ProgressBar pb = new() { Dock = DockStyle.Fill };
    readonly Label lbl = new() { Dock = DockStyle.Fill, Text = "Готов", TextAlign = ContentAlignment.MiddleLeft };
    Dictionary<string, string> saved = new();

    public MainForm()
    {
        Text = $"Ценники → Excel  v{Updater.Current.ToString(3)}";
        Size = new Size(1000, 420);
        StartPosition = FormStartPosition.CenterScreen;

        var dateRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        dateRow.Controls.Add(chkDate); dateRow.Controls.Add(dtp);
        dateRow.Controls.Add(chkVlm); dateRow.Controls.Add(cbVlm); dateRow.Controls.Add(btnVlmOff);

        cbMode.Items.AddRange(new object[] { "Обычное распознавание", "Точный режим — только для проблемных фото", "Точный режим — для всех фото (медленно)" });
        cbMode.SelectedIndex = 1;
        var modeRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        modeRow.Controls.Add(new Label { Text = "Распознавание:", AutoSize = true, Margin = new Padding(0, 7, 4, 0) });
        modeRow.Controls.Add(cbMode);
        modeRow.Controls.Add(chkTodo);
        modeRow.Controls.Add(chkPics);

        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 10, Padding = new Padding(10) };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
        foreach (var h in new[] { 34, 34, 34, 34, 34, 30, 34, 40, 24, 28 }) t.RowStyles.Add(new RowStyle(SizeType.Absolute, h));
        t.Controls.Add(tbTpl, 0, 0); t.Controls.Add(btnTpl, 1, 0);
        t.Controls.Add(tbIn, 0, 1); t.Controls.Add(btnIn, 1, 1);
        t.Controls.Add(tbOut, 0, 2); t.Controls.Add(btnOut, 1, 2);
        t.Controls.Add(dateRow, 0, 3); t.SetColumnSpan(dateRow, 2);
        t.Controls.Add(modeRow, 0, 4); t.SetColumnSpan(modeRow, 2);
        var optRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        optRow.Controls.Add(chkReview); optRow.Controls.Add(chkAutoUpd); optRow.Controls.Add(chkAutostart);
        t.Controls.Add(optRow, 0, 5); t.SetColumnSpan(optRow, 2);
        t.Controls.Add(tbToken, 0, 6); t.Controls.Add(btnUpd, 1, 6);
        t.Controls.Add(btnStart, 0, 7); t.SetColumnSpan(btnStart, 2);
        t.Controls.Add(pb, 0, 8); t.SetColumnSpan(pb, 2);
        t.Controls.Add(lbl, 0, 9); t.SetColumnSpan(lbl, 2);
        Controls.Add(t);

        btnTpl.Click += (_, _) =>
        {
            using var d = new OpenFileDialog { Filter = "Excel|*.xlsx" };
            if (d.ShowDialog() == DialogResult.OK) tbTpl.Text = d.FileName;
        };
        btnIn.Click += (_, _) =>
        {
            using var d = new FolderBrowserDialog();
            if (d.ShowDialog() == DialogResult.OK) tbIn.Text = d.SelectedPath;
        };
        btnOut.Click += (_, _) =>
        {
            using var d = new SaveFileDialog { Filter = "Excel|*.xlsx", FileName = "ценники.xlsx" };
            if (d.ShowDialog() == DialogResult.OK) tbOut.Text = d.FileName;
        };
        btnStart.Click += async (_, _) => await Run();
        btnVlmOff.Click += async (_, _) =>
        {
            btnVlmOff.Enabled = false;
            try
            {
                int n = await Vlm.UnloadAll();
                await Task.Delay(1500);
                var left = await Vlm.Loaded();
                lbl.Text = left.Count > 0 ? "Не удалось выгрузить: " + string.Join(", ", left)
                         : n > 0 ? "Нейросеть выгружена, видеопамять освобождена" : "Нейросеть не была загружена";
            }
            catch { lbl.Text = "Ollama не запущена — нейросеть не занимает память"; }
            finally { btnVlmOff.Enabled = true; }
        };

        LoadSettings();

        try { chkAutostart.Checked = Autostart.IsOn(); } catch { }
        chkAutostart.CheckedChanged += (_, _) =>
        {
            try
            {
                if (chkAutostart.Checked && !Updater.CanSelfUpdate)
                {
                    MessageBox.Show("Автозапуск работает только из собранной версии (PriceTagOcr.exe), не из dotnet run.");
                    chkAutostart.Checked = false;
                    return;
                }
                Autostart.Set(chkAutostart.Checked);
            }
            catch (Exception ex) { MessageBox.Show("Не удалось изменить автозапуск: " + ex.Message); }
        };
        FormClosing += (_, _) => SaveSettings();
        btnUpd.Click += async (_, _) => await CheckUpdate(false);
        Shown += async (_, _) =>
        {
            var last = Updater.TakeLastResult();
            if (last != null)
            {
                if (last.StartsWith("OK")) lbl.Text = $"Обновлено до версии {Updater.Current.ToString(3)}";
                else MessageBox.Show("Не удалось установить обновление:\n" + last +
                                     "\n\nСкачайте новую версию со страницы Releases и распакуйте вручную.");
            }
            _ = FillVlmModels();
            if (chkAutoUpd.Checked) await CheckUpdate(true);
        };
    }

    // Список моделей Ollama, умеющих читать картинки (если Ollama запущена).
    async Task FillVlmModels()
    {
        try
        {
            var models = await Vlm.VisionModels();
            var cur = cbVlm.Text;
            cbVlm.Items.Clear();
            foreach (var m in models) cbVlm.Items.Add(m);
            cbVlm.Text = cur;
        }
        catch { }
    }

    // ---------- обновление ----------
    async Task CheckUpdate(bool silent)
    {
        try
        {
            lbl.Text = "Проверка обновлений…";
            var rel = await Updater.CheckAsync(tbToken.Text);
            if (rel == null)
            {
                lbl.Text = "Готов";
                if (!silent) MessageBox.Show($"Установлена последняя версия ({Updater.Current.ToString(3)}).");
                return;
            }
            if (MessageBox.Show($"Доступна версия {rel.Version.ToString(3)} (у вас {Updater.Current.ToString(3)}). Обновить сейчас?",
                    "Обновление", MessageBoxButtons.YesNo) != DialogResult.Yes)
            { lbl.Text = "Готов"; return; }
            if (!Updater.CanSelfUpdate)
            {
                lbl.Text = "Готов";
                MessageBox.Show("Самообновление работает только из собранной версии (PriceTagOcr.exe), не из dotnet run.");
                return;
            }
            lbl.Text = "Скачивание обновления…";
            btnStart.Enabled = false; btnUpd.Enabled = false;
            await Updater.ApplyAsync(rel, tbToken.Text);
            SaveSettings();
            Environment.Exit(0); // сразу освобождаем файлы, чтобы скрипт мог их заменить
        }
        catch (Exception ex)
        {
            lbl.Text = "Готов";
            if (!silent)
                MessageBox.Show("Не удалось проверить обновления: " + ex.Message +
                                "\n\nЕсли репозиторий приватный, укажите токен GitHub (право Contents: Read).");
        }
    }

    // ---------- настройки ----------
    void LoadSettings()
    {
        try
        {
            if (File.Exists(SettingsPath))
                saved = JsonSerializer.Deserialize<Dictionary<string, string>>(File.ReadAllText(SettingsPath)) ?? new();
        }
        catch { }
        tbTpl.Text = saved.GetValueOrDefault("tpl", "");
        tbIn.Text = saved.GetValueOrDefault("in", "");
        tbOut.Text = saved.GetValueOrDefault("out", "");
        chkAutoUpd.Checked = saved.GetValueOrDefault("autoUpdate", "1") == "1";
        chkReview.Checked = saved.GetValueOrDefault("review", "1") == "1";
        chkTodo.Checked = saved.GetValueOrDefault("todo", "1") == "1";
        chkPics.Checked = saved.GetValueOrDefault("pics", "1") == "1";
        cbMode.SelectedIndex = int.TryParse(saved.GetValueOrDefault("mode", "1"), out var md) && md is >= 0 and <= 2 ? md : 1;
        tbToken.Text = saved.GetValueOrDefault("token", "");
        chkVlm.Checked = saved.GetValueOrDefault("vlm", "0") == "1";
        cbVlm.Text = saved.GetValueOrDefault("vlmModel", Vlm.DefaultModel);
        chkDate.Checked = saved.GetValueOrDefault("useDate", "") == "1";
        dtp.Value = DateTime.TryParseExact(saved.GetValueOrDefault("date", ""), "yyyy-MM-dd",
                        System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var d)
                    ? d : DateTime.Today.AddDays(-7);
    }

    void SaveSettings()
    {
        saved["tpl"] = tbTpl.Text.Trim();
        saved["in"] = tbIn.Text.Trim();
        saved["out"] = tbOut.Text.Trim();
        saved["autoUpdate"] = chkAutoUpd.Checked ? "1" : "0";
        saved["review"] = chkReview.Checked ? "1" : "0";
        saved["todo"] = chkTodo.Checked ? "1" : "0";
        saved["pics"] = chkPics.Checked ? "1" : "0";
        saved["mode"] = cbMode.SelectedIndex.ToString();
        saved["token"] = tbToken.Text.Trim();
        saved["vlm"] = chkVlm.Checked ? "1" : "0";
        saved["vlmModel"] = cbVlm.Text.Trim();
        saved["useDate"] = chkDate.Checked ? "1" : "0";
        saved["date"] = dtp.Value.ToString("yyyy-MM-dd");
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(saved));
        }
        catch { }
    }

    // ---------- сети из Лист2 ----------
    static XLWorkbook OpenShared(string path)
    {
        // Копируем в память: ClosedXML читает поток и после конструктора, закрывать его нельзя.
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var ms = new MemoryStream();
        fs.CopyTo(ms);
        ms.Position = 0;
        return new XLWorkbook(ms);
    }

    static List<Chain> ReadChains(XLWorkbook wb)
    {
        var ws2 = wb.Worksheets.FirstOrDefault(w => w.Name == "Лист2")
                  ?? throw new Exception("В файле нет листа «Лист2».");
        var res = new List<Chain>();
        int lastCol = ws2.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 2;
        for (int c = 3; c <= lastCol; c++)
        {
            var name = ws2.Cell(1, c).GetString().Trim();
            if (name.Length > 0 && !IsCodeHeader(name)) res.Add(new Chain(name, c));
        }
        return res;
    }

    static bool IsCodeHeader(string h)
    {
        var l = h.ToLowerInvariant();
        return l.Contains("штрих") || l.Contains("ean") || l.Contains("артикул") || Regex.IsMatch(l, @"(^|\s)код");
    }

    // Список товаров Лист2 и (если есть колонка «Код»/«Штрихкод»/«EAN») индекс код -> строка.
    static (List<(int Row, string Name)> List, Dictionary<string, int>? Codes, int CodeCol) ReadList(XLWorkbook wb)
    {
        var ws2 = wb.Worksheets.FirstOrDefault(w => w.Name == "Лист2")
                  ?? throw new Exception("В файле нет листа «Лист2».");
        int last = ws2.LastRowUsed()?.RowNumber() ?? 1;
        var list = new List<(int Row, string Name)>();
        for (int r = 2; r <= last; r++)
        {
            var n = ws2.Cell(r, 1).GetString();
            if (!string.IsNullOrWhiteSpace(n)) list.Add((r, n));
        }
        int lastCol = ws2.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 1;
        Dictionary<string, int>? codes = null;
        int codeCol = 0;
        for (int c = 2; c <= lastCol; c++)
        {
            if (!IsCodeHeader(ws2.Cell(1, c).GetString())) continue;
            if (codeCol == 0) codeCol = c;
            codes ??= new Dictionary<string, int>();
            foreach (var (row, _) in list)
                foreach (var code in Regex.Split(ws2.Cell(row, c).GetString(), @"[^\d]+").Where(x => x.Length >= 4))
                    codes.TryAdd(code, row);
        }
        return (list, codes, codeCol);
    }

    // Цены, уже стоящие в Лист2 (в столбцах сетей) — для сравнения с другими сетями.
    static Dictionary<(int Col, int Row), double> ReadExisting(XLWorkbook wb, List<Chain> chains, List<(int Row, string Name)> list)
    {
        var ws2 = wb.Worksheets.First(w => w.Name == "Лист2");
        var res = new Dictionary<(int, int), double>();
        foreach (var c in chains)
            foreach (var (row, _) in list)
            {
                var cell = ws2.Cell(row, c.Col);
                if (cell.DataType == XLDataType.Number && cell.GetDouble() > 0) res[(c.Col, row)] = cell.GetDouble();
            }
        return res;
    }

    static double Median(List<double> v)
    {
        var s = v.OrderBy(x => x).ToList();
        return s.Count % 2 == 1 ? s[s.Count / 2] : (s[s.Count / 2 - 1] + s[s.Count / 2]) / 2;
    }

    // Аномалия цены: в 2+ раза от прошлой записанной или в 2,5+ раза от других сетей — на проверку.
    static void CheckAnomalies(List<Item> items, Dictionary<(int Col, int Row), double> existing)
    {
        // нейросеть и Paddle прочитали разные цены (или ценник нашёл только Paddle) — на проверку
        foreach (var it in items.Where(i => i.Tag.Doubt && i.M.Status is "OK" or "Проверить" && i.M.ListRow > 0))
        {
            it.M = it.M with { Status = "Проверить", Reason = it.Tag.Why };
            it.Anomaly = true;
        }
        foreach (var it in items.Where(i => i.M.Status is "OK" or "Проверить" && i.M.ListRow > 0 && i.Price != null && i.Chain.Col > 0))
        {
            decimal p = it.Price!.Value;
            string? why = null;
            var prev = History.Get(it.Chain.Name, it.M.ListName);
            if (prev != null && prev.Price > 0)
            {
                double r = (double)(p / prev.Price);
                if (r > 2 || r < 0.5) why = $"цена {p:0.00} сильно отличается от прошлой {prev.Price:0.00} ({prev.Date})";
            }
            if (why == null)
            {
                var others = existing.Where(kv => kv.Key.Row == it.M.ListRow && kv.Key.Col != it.Chain.Col).Select(kv => kv.Value)
                    .Concat(items.Where(x => x != it && x.M.ListRow == it.M.ListRow && x.Chain.Col != it.Chain.Col
                                             && x.M.Status is "OK" or "Проверить" && x.Price != null)
                                 .Select(x => (double)x.Price!.Value))
                    .Where(v => v > 0).ToList();
                if (others.Count > 0)
                {
                    double med = Median(others), r = (double)p / med;
                    if (r > 2.5 || r < 0.4) why = $"цена {p:0.00} сильно отличается от других сетей (≈{med:0.00})";
                }
            }
            if (why != null)
            {
                it.M = it.M with { Status = "Проверить", Reason = why };
                it.Anomaly = true;
            }
        }
    }

    // ---------- дата фото ----------
    static DateTime PhotoDate(string path)
    {
        try
        {
            using var ms = new MemoryStream(File.ReadAllBytes(path));
            using var img = Image.FromStream(ms, false, false);
            var pi = img.GetPropertyItem(0x9003); // DateTimeOriginal
            var s = System.Text.Encoding.ASCII.GetString(pi!.Value ?? Array.Empty<byte>()).TrimEnd('\0');
            if (DateTime.TryParseExact(s, "yyyy:MM:dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None, out var d)) return d;
        }
        catch { }
        return File.GetLastWriteTime(path);
    }

    static readonly object LogGate = new();
    static void LogError(string file, Exception ex)
    {
        try
        {
            string log = Path.Combine(Path.GetDirectoryName(SettingsPath)!, "error.log");
            Directory.CreateDirectory(Path.GetDirectoryName(log)!);
            lock (LogGate) File.AppendAllText(log, $"{DateTime.Now:s} {file}\n{ex}\n\n");
        }
        catch { }
    }

    void ShowError(Exception ex)
    {
        string log = Path.Combine(Path.GetDirectoryName(SettingsPath)!, "error.log");
        try { Directory.CreateDirectory(Path.GetDirectoryName(log)!); File.WriteAllText(log, ex.ToString()); } catch { }
        var top = string.Join("\n", (ex.StackTrace ?? "").Split('\n').Take(6));
        MessageBox.Show($"{ex.GetType().Name}: {ex.Message}\n\n{top}\n\nПолный текст ошибки: {log}");
    }

    // ---------- запуск ----------
    async Task Run()
    {
        string tpl = tbTpl.Text.Trim();
        string dir = tbIn.Text.Trim();
        if (!File.Exists(tpl)) { MessageBox.Show("Выберите файл хаммеры.xlsx."); return; }
        if (!Directory.Exists(dir)) { MessageBox.Show("Выберите папку с фото."); return; }
        if (string.IsNullOrWhiteSpace(tbOut.Text)) { MessageBox.Show("Укажите, куда сохранить результат."); return; }
        if (string.Equals(Path.GetFullPath(tpl), Path.GetFullPath(tbOut.Text.Trim()), StringComparison.OrdinalIgnoreCase))
        { MessageBox.Show("Сохраняйте результат в другой файл, чтобы не затереть исходный."); return; }
        SaveSettings();

        btnStart.Enabled = false;
        try
        {
            DateTime? from = chkDate.Checked ? dtp.Value.Date : null;
            var exts = new[] { ".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp" };
            lbl.Text = "Поиск фото…";
            var jobs = await Task.Run(() =>
            {
                var list = new List<string>();
                int skipped = 0;
                var files = Directory.EnumerateFiles(dir)
                    .Where(f => exts.Contains(Path.GetExtension(f).ToLowerInvariant()))
                    .OrderBy(f => f, StringComparer.OrdinalIgnoreCase);
                foreach (var f in files)
                {
                    if (from is DateTime d && PhotoDate(f) < d) { skipped++; continue; }
                    list.Add(f);
                }
                return (list, skipped);
            });
            if (jobs.list.Count == 0)
            {
                MessageBox.Show($"Нет фото для обработки (пропущено старых: {jobs.skipped}).");
                lbl.Text = "Готов";
                return;
            }

            // нейросеть: проверяем, что Ollama запущена и модель скачана; иначе — предложить продолжить без неё
            string? vlmModel = null;
            if (chkVlm.Checked)
            {
                string model = string.IsNullOrWhiteSpace(cbVlm.Text) ? Vlm.DefaultModel : cbVlm.Text.Trim();
                lbl.Text = "Загрузка нейросети…";
                var problem = await Vlm.Check(model);
                if (problem == null)
                {
                    try { await Vlm.Warmup(model); vlmModel = model; }
                    catch (Exception ex) { problem = "Модель не загрузилась: " + ex.Message; }
                }
                if (problem != null &&
                    MessageBox.Show($"Нейросеть недоступна.\n{problem}\n\nПродолжить без неё?", "Нейросеть",
                                    MessageBoxButtons.YesNo) != DialogResult.Yes)
                { lbl.Text = "Готов"; return; }
            }
            int vlmFails = 0, vlmDone = 0;

            Ocr.Mode = (OcrMode)Math.Max(0, cbMode.SelectedIndex);
            pb.Maximum = jobs.list.Count; pb.Value = 0;
            var results = new List<TagRow>[jobs.list.Count];
            int done = 0;
            await Parallel.ForEachAsync(
                Enumerable.Range(0, jobs.list.Count),
                new ParallelOptions { MaxDegreeOfParallelism = Math.Max(2, Environment.ProcessorCount - 1) },
                async (i, ct) =>
                {
                    var f = jobs.list[i];
                    try { results[i] = await Ocr.Recognize(f); }
                    catch (Exception ex)
                    {
                        var root = ex.GetBaseException();
                        LogError(f, ex);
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
                        catch (Exception ex) { LogError(f + " (нейросеть)", ex); Interlocked.Increment(ref vlmFails); }
                    }
                    int n = Interlocked.Increment(ref done);
                    BeginInvoke(() => { pb.Value = n; lbl.Text = $"{n} / {jobs.list.Count}"; });
                });

            var all = results.SelectMany(r => r).ToList();
            string summary = "";
            lbl.Text = "Сопоставление с Лист2…";
            XLWorkbook? wb = null;
            try
            {
                List<ChainRows> perChain = null!;
                List<(int Row, string Name)> list = null!;
                List<Item> items = null!;
                List<Chain> chainsAll = null!;
                int codeCol = 0;
                bool todo = chkTodo.Checked;
                Thumbs.On = chkPics.Checked;
                await Task.Run(() =>
                {
                    wb = OpenShared(tpl);
                    var chains = ReadChains(wb);
                    bool Belongs(TagRow t, Chain c) => t.Key.Length > 0 && c.Name.Contains(t.Key, StringComparison.OrdinalIgnoreCase);
                    perChain = chains
                        .Select(c => new ChainRows(c, all.Where(t => Belongs(t, c)).Select(t => t.Row).ToList()))
                        .Where(cr => cr.Rows.Count > 0).ToList();
                    var unknown = all.Where(t => !chains.Any(c => Belongs(t, c))).Select(t => t.Row).ToList();
                    if (unknown.Count > 0) perChain.Add(new ChainRows(new Chain("Сеть не определена", 0), unknown));
                    var (l, codes, cc) = ReadList(wb);
                    list = l;
                    codeCol = cc;
                    chainsAll = chains;
                    items = MatchAll(perChain, list, codes);
                    CheckAnomalies(items, ReadExisting(wb, chains, list));
                });

                var toReview = items.Where(NeedsReview).ToList();
                if (chkReview.Checked && toReview.Count > 0)
                {
                    lbl.Text = $"Проверка: {toReview.Count} ценников";
                    using var f = new ReviewForm(toReview, list.Select(x => x.Name).ToList());
                    if (f.ShowDialog(this) != DialogResult.OK) { lbl.Text = "Сохранение отменено"; return; }
                }
                ApplyDecisions(items, list);
                Dict.Save();

                lbl.Text = "Сохранение…";
                await Task.Run(() =>
                {
                    WriteRaw(wb!, perChain);
                    summary = WriteResults(wb!, items, codeCol, todo ? chainsAll : null, list);
                    wb!.SaveAs(tbOut.Text.Trim());
                });
                History.Save();
            }
            finally { wb?.Dispose(); }
            string vlmInfo = vlmModel == null ? "" : vlmFails >= 3
                ? $" Нейросеть отключилась после сбоев (прочитано {vlmDone} фото), подробности в error.log."
                : $" Нейросеть: {vlmDone} фото.";
            lbl.Text = $"Готово: фото {jobs.list.Count}, пропущено старых: {jobs.skipped}. {summary}{vlmInfo}";
        }
        catch (Exception ex) { ShowError(ex); }
        finally { btnStart.Enabled = true; }
    }

    // ---------- Excel ----------
    static string Unique(XLWorkbook wb, string name)
    {
        string n = name; int i = 2;
        while (wb.Worksheets.Any(w => w.Name == n)) n = $"{name} ({i++})";
        return n;
    }

    static void SetWidths(IXLWorksheet ws, params double[] w)
    {
        for (int i = 0; i < w.Length; i++) ws.Column(i + 1).Width = w[i];
    }

    static void Header(IXLWorksheet ws, params string[] h)
    {
        for (int c = 0; c < h.Length; c++) ws.Cell(1, c + 1).Value = h[c];
        ws.Row(1).Style.Font.Bold = true;
    }

    static void WriteRaw(XLWorkbook wb, List<ChainRows> perChain)
    {
        var ws = wb.AddWorksheet(Unique(wb, "Ценники"));
        Header(ws, "Сеть", "Наименование", "Цена", "Код", "Файл");
        int r = 2;
        foreach (var cr in perChain)
            foreach (var x in cr.Rows)
            {
                ws.Cell(r, 1).Value = cr.Chain.Name;
                ws.Cell(r, 2).Value = x.Name;
                if (x.Price is decimal p) ws.Cell(r, 3).Value = (double)p;
                ws.Cell(r, 4).Value = x.Code;
                Thumbs.Put(ws, r, 5, x);
                r++;
            }
        ws.Column(3).Style.NumberFormat.Format = "0.00";
        SetWidths(ws, 18, 60, 10, 16, Thumbs.On ? 33 : 22);
    }

    static List<Item> MatchAll(List<ChainRows> perChain, List<(int Row, string Name)> list, Dictionary<string, int>? codes)
    {
        var items = new List<Item>();
        foreach (var cr in perChain)
        {
            if (cr.Chain.Col == 0)
            {
                foreach (var x in cr.Rows)
                    items.Add(new Item { Chain = cr.Chain, Tag = x,
                        M = new MatchResult(x, 0, "", 0, "Не найдено", "не удалось определить сеть или нет её столбца в Лист2") });
                continue;
            }
            foreach (var m in Matcher.Run(cr.Rows, list, cr.Chain.Name, codes))
                items.Add(new Item { Chain = cr.Chain, Tag = m.Tag, M = m });
        }
        return items;
    }

    // В окно проверки: всё, что не найдено уверенно, если есть цена и известна сеть (кроме «не записывать» из справочника).
    static bool NeedsReview(Item it) =>
        it.Chain.Col > 0 && it.Tag.Price != null && it.M.Status is not ("OK" or "Ассортимент")
        && (it.M.Source is not ("справочник" or "код") || it.Anomaly);

    static void ApplyDecisions(List<Item> items, List<(int Row, string Name)> list)
    {
        foreach (var it in items.Where(i => i.UserChoice != null))
        {
            if (it.UserChoice!.Length == 0)
            {
                it.M = it.M with { Status = "Не найдено", Reason = "вы отметили «не записывать»", Source = "вы", ListRow = 0, ListName = "" };
                if (it.Remember) Dict.Set(it.Chain.Name, it.Tag, Dict.Skip);
                continue;
            }
            var hit = list.FirstOrDefault(x => Matcher.Clean(x.Name) == it.UserChoice);
            if (hit.Row == 0) continue;
            it.M = it.M with { Status = "OK", Reason = "", Source = "вы", ListRow = hit.Row, ListName = hit.Name, Score = 1 };
            if (it.Remember) Dict.Set(it.Chain.Name, it.Tag, it.UserChoice);
        }

        // Один товар на нескольких фото: одинаковая цена — пишем один раз; разные цены — в «Не найдено».
        foreach (var g in items.Where(i => i.M.Status is "OK" or "Проверить" && i.M.ListRow > 0)
                               .GroupBy(i => (i.Chain.Col, i.M.ListRow)).Where(g => g.Count() > 1).ToList())
        {
            var arr = g.ToList();
            if (arr.Select(i => i.Price).Distinct().Count() == 1)
                foreach (var i in arr.Skip(1))
                    i.M = i.M with { Status = "Не найдено", Reason = $"повтор: {Matcher.Clean(i.M.ListName)} уже записан с той же ценой" };
            else
                foreach (var i in arr)
                    i.M = i.M with { Status = "Не найдено", Reason = $"товар попался на нескольких фото с разной ценой ({arr.Count}): {Matcher.Clean(i.M.ListName)}" };
        }
    }

    static string WriteResults(XLWorkbook wb, List<Item> items, int codeCol, List<Chain>? todoChains, List<(int Row, string Name)> list)
    {
        var ws2 = wb.Worksheets.First(w => w.Name == "Лист2");
        var wm = wb.AddWorksheet(Unique(wb, "Сопоставление"));
        Header(wm, "Сеть", "Файл", "Ценник", "Товар в Лист2", "Цена", "Совпадение, %", "Статус", "Источник");
        var wn = wb.AddWorksheet(Unique(wb, "Не найдено"));
        Header(wn, "Сеть", "Файл", "Ценник", "Цена", "Причина");
        int rm = 2, rn = 2, ok = 0, chk = 0, nf = 0, asr = 0;
        var written = new Dictionary<(int Col, int Row), decimal>();
        foreach (var it in items.Where(i => i.M.Status != "Ассортимент"))
        {
            var m = it.M;
            if (m.Status != "Не найдено" && it.Price != null && m.ListRow > 0)
            {
                var cell = ws2.Cell(m.ListRow, it.Chain.Col);
                cell.Value = (double)it.Price.Value;
                bool review = m.Status == "Проверить";
                if (review) { cell.Style.Fill.BackgroundColor = XLColor.Yellow; chk++; } else ok++;
                wm.Cell(rm, 1).Value = it.Chain.Name;
                Thumbs.Put(wm, rm, 2, it.Tag);
                wm.Cell(rm, 3).Value = it.Tag.Name;
                wm.Cell(rm, 4).Value = Matcher.Clean(m.ListName);
                wm.Cell(rm, 5).Value = (double)it.Price.Value;
                wm.Cell(rm, 6).Value = Math.Round(m.Score * 100);
                wm.Cell(rm, 7).Value = m.Status;
                wm.Cell(rm, 8).Value = m.Source;
                if (review) wm.Row(rm).Style.Fill.BackgroundColor = XLColor.Yellow;
                written[(it.Chain.Col, m.ListRow)] = it.Price.Value;
                History.Set(it.Chain.Name, m.ListName, it.Price.Value);
                // штрихкод товара — в колонку кода Лист2 (если она есть и ячейка пустая), только для уверенных совпадений
                if (codeCol > 0 && Ean.Valid(it.Tag.Ean) && (m.Source is "вы" or "справочник" or "код" || (m.Status == "OK" && m.Score >= 0.9))
                    && ws2.Cell(m.ListRow, codeCol).IsEmpty())
                    ws2.Cell(m.ListRow, codeCol).SetValue(it.Tag.Ean);
                rm++;
            }
            else
            {
                nf++;
                wn.Cell(rn, 1).Value = it.Chain.Name;
                Thumbs.Put(wn, rn, 2, it.Tag);
                wn.Cell(rn, 3).Value = it.Tag.Name;
                if (it.Price is decimal p) wn.Cell(rn, 4).Value = (double)p;
                wn.Cell(rn, 5).Value = m.Reason;
                rn++;
            }
        }
        // «В ассортименте»: цена во все аналоги, у которых нет своего точного ценника. Голубая заливка.
        var assortColor = XLColor.FromHtml("#BDD7EE");
        foreach (var it in items.Where(i => i.M.Status == "Ассортимент" && i.Price != null && i.UserChoice != ""))
        {
            int added = 0;
            foreach (var (row, name) in it.M.Targets ?? new())
            {
                // у товара есть свой точный ценник (даже если он ушёл в «Не найдено» из-за повторов) — не трогаем
                if (items.Any(x => x.M.Status != "Ассортимент" && x.M.ListRow == row && x.Chain.Col == it.Chain.Col)) continue;
                if (written.TryGetValue((it.Chain.Col, row), out var had))
                {
                    if (had != it.Price!.Value)
                    {
                        nf++;
                        wn.Cell(rn, 1).Value = it.Chain.Name; Thumbs.Put(wn, rn, 2, it.Tag); wn.Cell(rn, 3).Value = it.Tag.Name;
                        wn.Cell(rn, 4).Value = (double)it.Price!.Value;
                        wn.Cell(rn, 5).Value = $"ассортимент: для «{Matcher.Clean(name)}» уже записана другая цена ({had:0.00}) с другого ценника «в ассортименте»";
                        rn++;
                    }
                    continue; // у товара есть точный ценник или уже записан
                }
                var cell = ws2.Cell(row, it.Chain.Col);
                cell.Value = (double)it.Price!.Value;
                cell.Style.Fill.BackgroundColor = assortColor;
                written[(it.Chain.Col, row)] = it.Price.Value;
                History.Set(it.Chain.Name, name, it.Price.Value);
                wm.Cell(rm, 1).Value = it.Chain.Name;
                Thumbs.Put(wm, rm, 2, it.Tag);
                wm.Cell(rm, 3).Value = it.Tag.Name + " (в ассортименте)";
                wm.Cell(rm, 4).Value = Matcher.Clean(name);
                wm.Cell(rm, 5).Value = (double)it.Price.Value;
                wm.Cell(rm, 7).Value = "Ассортимент";
                wm.Cell(rm, 8).Value = "ассортимент";
                wm.Row(rm).Style.Fill.BackgroundColor = assortColor;
                rm++; asr++; added++;
            }
            if (added == 0 && (it.M.Targets?.Count ?? 0) > 0 && it.M.Targets!.All(tg => items.Any(x => x.M.Status != "Ассортимент" && x.M.ListRow == tg.Row && x.Chain.Col == it.Chain.Col)))
            {
                nf++;
                wn.Cell(rn, 1).Value = it.Chain.Name; Thumbs.Put(wn, rn, 2, it.Tag); wn.Cell(rn, 3).Value = it.Tag.Name;
                wn.Cell(rn, 4).Value = (double)it.Price!.Value;
                wn.Cell(rn, 5).Value = "в ассортименте: у всех аналогов есть свои точные ценники";
                rn++;
            }
        }

        SetWidths(wm, 18, Thumbs.On ? 33 : 22, 50, 50, 10, 14, 12, 12);
        SetWidths(wn, 18, Thumbs.On ? 33 : 22, 50, 10, 60);

        // «Доснять»: товары Лист2, у которых по сети так и нет цены — чек-лист на следующий поход
        int todoCount = 0;
        if (todoChains != null)
        {
            var wt = wb.AddWorksheet(Unique(wb, "Доснять"));
            Header(wt, "Сеть", "Товар без цены");
            int rt = 2;
            foreach (var c in todoChains)
                foreach (var (row, name) in list.OrderBy(x => Matcher.Clean(x.Name)))
                    if (ws2.Cell(row, c.Col).IsEmpty())
                    {
                        wt.Cell(rt, 1).Value = c.Name;
                        wt.Cell(rt, 2).Value = Matcher.Clean(name);
                        rt++; todoCount++;
                    }
            SetWidths(wt, 18, 70);
            wt.SheetView.FreezeRows(1);
            wt.RangeUsed()?.SetAutoFilter();
        }
        string todoTxt = todoChains != null ? $", доснять: {todoCount}" : "";
        return $"Лист2: записано {ok + chk} (проверить: {chk}), в ассортименте: {asr}, не найдено: {nf}{todoTxt}. В справочнике: {Dict.Count}.";
    }
}
