using System.IO.Compression;
using System.Text.Json;

// Вкладка «Парсер сетей»: сбор цен «Красное&Белое» и «Бристоль» (Петропавловск-Камчатский) в Excel.
// Режим берётся из блока «Работа в сети» первой вкладки: на этом ПК / сервер — сбор здесь,
// клиент — задание уходит на сервер (браузер нужен только там), Excel сохраняется на клиенте.
partial class MainForm
{
    sealed record CatItem(string Id, string Title)
    {
        public string Suffix = "";
        public override string ToString() => Title + Suffix;
    }

    readonly ComboBox cbPNet = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    readonly CheckedListBox clbPCats = new() { CheckOnClick = true, IntegralHeight = false };
    readonly Button btnPAll = new() { Text = "Выбрать все" };
    readonly Button btnPNone = new() { Text = "Снять все" };
    readonly Button btnPRefresh = new() { Text = "Обновить категории" };
    readonly CheckBox chkPShow = new() { Text = "Показывать окно браузера (если сайт не открывается без него)", AutoSize = true };
    readonly TextBox tbPDir = new() { PlaceholderText = "Папка с файлами bristol_*.json (по умолчанию «Загрузки»)" };
    readonly Button btnPDir = new() { Text = "Выбрать…" };
    readonly Button btnPScan = new() { Text = "Обновить список" };
    readonly Button btnPBookmark = new() { Text = "Кнопка для браузера" };
    readonly Label lblPFiles = new() { AutoSize = true, ForeColor = Color.DimGray };
    readonly TextBox tbPOut = new() { PlaceholderText = "Папка для готового Excel (по умолчанию — рабочий стол)" };
    readonly Button btnPOut = new() { Text = "Выбрать…" };
    readonly Button btnPStart = new() { Text = "Старт" };
    readonly Button btnPStop = new() { Text = "Стоп", Enabled = false };
    readonly ThemedProgress pbP = new();
    readonly Label lblP = new() { Text = "Готов" };
    readonly TextBox tbPLog = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical };
    GroupBox? gbBristol;
    CancellationTokenSource? pCts;
    string pRemoteId = "";

    Control BuildParserTab(float k)
    {
        int S(int v) => (int)Math.Round(v * k);
        Label L(string t) => new() { Text = t, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(3), S(6), S(6), S(3)) };
        FlowLayoutPanel Row(params Control[] cs)
        {
            var f = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Margin = Padding.Empty };
            foreach (var c in cs) f.Controls.Add(c);
            return f;
        }
        GroupBox Box(string title, Control inner)
        {
            var g = new CardBox { Text = title, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill,
                                   Padding = new Padding(S(8), S(4), S(8), S(6)), Margin = new Padding(0, 0, 0, S(6)) };
            inner.Location = new Point(S(8), S(20));
            g.Controls.Add(inner);
            return g;
        }
        void Fix(Control c, int w) { c.Width = S(w); c.Margin = new Padding(S(3)); }
        void Btn(Button b) { b.AutoSize = true; b.MinimumSize = new Size(S(110), 0); b.Margin = new Padding(S(3)); }

        cbPNet.Items.AddRange(new object[] { "Красное&Белое (сайт, автоматически)", "Бристоль (из файлов с кнопки в браузере)" });
        cbPNet.SelectedIndex = 0;
        Fix(cbPNet, 330); Fix(tbPDir, 420); Fix(tbPOut, 560);
        foreach (var b in new[] { btnPAll, btnPNone, btnPRefresh, btnPDir, btnPScan, btnPBookmark, btnPOut }) Btn(b);
        btnPStart.Height = S(36); btnPStart.Width = S(130); btnPStart.Margin = new Padding(S(3), S(6), S(3), S(6));
        btnPStop.Height = S(36); btnPStop.Width = S(90); btnPStop.Margin = new Padding(S(3), S(6), S(3), S(6));
        clbPCats.Size = new Size(S(560), S(180)); clbPCats.Margin = new Padding(S(3));
        pbP.Size = new Size(S(560), S(16)); pbP.Margin = new Padding(S(3));
        lblP.AutoSize = true; lblP.MaximumSize = new Size(S(760), 0); lblP.Margin = new Padding(S(3));
        tbPLog.Size = new Size(S(560), S(110)); tbPLog.Margin = new Padding(S(3));

        var what = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Margin = Padding.Empty };
        what.Controls.Add(Row(L("Сеть:"), cbPNet), 0, 0);
        what.Controls.Add(chkPShow, 0, 1);
        what.Controls.Add(clbPCats, 0, 2);
        what.Controls.Add(Row(btnPAll, btnPNone, btnPRefresh), 0, 3);

        var br = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Margin = Padding.Empty };
        br.Controls.Add(Row(tbPDir, btnPDir), 0, 0);
        br.Controls.Add(Row(btnPBookmark, btnPScan), 0, 1);
        br.Controls.Add(lblPFiles, 0, 2);
        var note = new Label
        {
            AutoSize = true, MaximumSize = new Size(S(560), 0), ForeColor = Color.DimGray, Margin = new Padding(S(3)),
            Text = "Сайт Бристоля блокирует автосбор. Один раз добавьте «Кнопку для браузера» на панель закладок (Firefox), " +
                   "затем на bristol.ru выберите Петропавловск-Камчатский, откройте категорию и нажмите закладку — " +
                   "файл bristol_*.json сохранится в «Загрузки». Повторите для нужных категорий и нажмите «Старт».",
        };
        br.Controls.Add(note, 0, 3);
        gbBristol = Box("Бристоль — файлы, сохранённые кнопкой", br);

        var res = Row(tbPOut, btnPOut);

        var root = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1, Margin = Padding.Empty };
        root.Controls.Add(Box("Что собирать", what), 0, 0);
        root.Controls.Add(gbBristol, 0, 1);
        root.Controls.Add(Box("Куда сохранить", res), 0, 2);
        root.Controls.Add(Row(btnPStart, btnPStop), 0, 3);
        root.Controls.Add(pbP, 0, 4);
        root.Controls.Add(lblP, 0, 5);
        root.Controls.Add(tbPLog, 0, 6);
        return root;
    }

    void InitParserTab()
    {
        cbPNet.SelectedIndexChanged += (_, _) => FillParserCats();
        btnPAll.Click += (_, _) => { for (int i = 0; i < clbPCats.Items.Count; i++) clbPCats.SetItemChecked(i, true); };
        btnPNone.Click += (_, _) => { for (int i = 0; i < clbPCats.Items.Count; i++) clbPCats.SetItemChecked(i, false); };
        btnPDir.Click += (_, _) =>
        {
            using var d = new FolderBrowserDialog { Description = "Папка с файлами bristol_*.json", SelectedPath = BristolDir() };
            if (d.ShowDialog() != DialogResult.OK) return;
            tbPDir.Text = d.SelectedPath;
            ScanBristol();
        };
        tbPDir.Leave += (_, _) => ScanBristol();
        btnPScan.Click += (_, _) => ScanBristol();
        btnPBookmark.Click += (_, _) =>
        {
            try
            {
                var path = BristolParser.ExtractBookmarklet();
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true });
            }
            catch (Exception ex) { MessageBox.Show("Не удалось открыть страницу кнопки: " + ex.Message); }
        };
        btnPOut.Click += (_, _) =>
        {
            using var d = new FolderBrowserDialog { Description = "Куда сохранять Excel", SelectedPath = OutDir() };
            if (d.ShowDialog() == DialogResult.OK) tbPOut.Text = d.SelectedPath;
        };
        btnPRefresh.Click += async (_, _) => await RefreshKbCats();
        btnPStart.Click += async (_, _) => await RunParser();
        btnPStop.Click += async (_, _) => await StopParser();
        FillParserCats();
    }

    string BristolDir() => string.IsNullOrWhiteSpace(tbPDir.Text) ? BristolParser.DefaultFolder : tbPDir.Text.Trim();
    string OutDir() => string.IsNullOrWhiteSpace(tbPOut.Text) ? Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory) : tbPOut.Text.Trim();
    bool ParserIsBristol => cbPNet.SelectedIndex == 1;

    List<ParseCat> SavedNewKbCats()
    {
        try { return JsonSerializer.Deserialize<List<ParseCat>>(saved.GetValueOrDefault("pCatsKb", "[]"), Net.Json) ?? new(); }
        catch { return new(); }
    }

    // Читает актуальный список групп с сайта; новые (которых нет во встроенном списке) добавляются в окно и отмечаются.
    async Task RefreshKbCats()
    {
        if (ParserIsBristol) return;
        bool remote = cbRole.SelectedIndex == 2;
        if (!remote && !ParserRunner.Gate.Wait(0)) { MessageBox.Show("Сбор уже идёт. Дождитесь окончания."); return; }
        SetParserBusy(true);
        btnPStop.Enabled = false;
        tbPLog.Clear(); lblP.Text = "Читаю список групп с сайта…";
        try
        {
            List<ParseCat> site;
            if (remote)
            {
                var (bytes, _) = await RunParserRemote(new ParseOptions("kb-cats", null, chkPShow.Checked), false);
                site = JsonSerializer.Deserialize<List<ParseCat>>(bytes, Net.Json) ?? new();
            }
            else site = await Task.Run(() => KbParser.FetchCategories(chkPShow.Checked, PLog));
            var known = KbParser.Categories.Select(c => c.Id).ToHashSet();
            var extra = site.Where(c => !known.Contains(c.Id)).GroupBy(c => c.Id).Select(g => g.First()).ToList();
            var onSite = site.Select(c => c.Id).ToHashSet();
            var gone = KbParser.Categories.Where(c => !onSite.Contains(c.Id)).ToList();
            saved["pCatsKb"] = JsonSerializer.Serialize(extra);
            SaveSettings();
            FillParserCats();
            lblP.Text = (extra.Count == 0 ? "Новых групп нет — список совпадает с сайтом." : $"Новые группы на сайте: {string.Join(", ", extra.Select(c => c.Title))} — добавлены в список и отмечены.") +
                        (gone.Count > 0 ? $"\nНет на сайте: {string.Join(", ", gone.Select(c => c.Title))}." : "");
        }
        catch (ParseException ex) { lblP.Text = "Ошибка: " + ex.Message; MessageBox.Show(ex.Message, "Парсер сетей"); }
        catch (Exception ex)
        {
            LogError("парсер сетей: категории", ex);
            lblP.Text = "Ошибка: " + ex.GetBaseException().Message;
            MessageBox.Show(ex.GetBaseException().Message, "Парсер сетей");
        }
        finally
        {
            if (!remote) ParserRunner.Gate.Release();
            SetParserBusy(false);
        }
    }

    void FillParserCats()
    {
        bool br = ParserIsBristol;
        if (gbBristol != null) gbBristol.Visible = br;
        chkPShow.Visible = !br;
        btnPRefresh.Visible = !br;
        clbPCats.Items.Clear();
        foreach (var c in br ? BristolParser.Categories : KbParser.Categories) clbPCats.Items.Add(new CatItem(c.Id, c.Title), true);
        if (!br)
            foreach (var c in SavedNewKbCats()) clbPCats.Items.Add(new CatItem(c.Id, c.Title) { Suffix = "  — новая" }, true);
        if (br) ScanBristol();
    }

    // Какие категории Бристоля уже сохранены кнопкой: у найденных — число товаров, отмечены только они.
    void ScanBristol()
    {
        if (!ParserIsBristol) return;
        var found = BristolParser.LoadFiles(BristolDir());
        for (int i = 0; i < clbPCats.Items.Count; i++)
        {
            var it = (CatItem)clbPCats.Items[i];
            it.Suffix = found.TryGetValue(it.Id, out var f) ? $" — {f.Count} тов." : " — нет файла";
            clbPCats.Items[i] = it;
            clbPCats.SetItemChecked(i, found.ContainsKey(it.Id));
        }
        for (int i = clbPCats.Items.Count - 1; i >= 0; i--)
            if (BristolParser.Categories.All(c => c.Id != ((CatItem)clbPCats.Items[i]).Id)) clbPCats.Items.RemoveAt(i);
        var fresh = found.Values.Where(f => BristolParser.Categories.All(c => c.Id != f.Id)).OrderBy(f => f.Title).ToList();
        foreach (var f in fresh) clbPCats.Items.Add(new CatItem(f.Id, f.Title) { Suffix = $"  — новая, {f.Count} тов." }, true);
        lblPFiles.Text = $"Найдено категорий с файлами: {found.Count} (папка {BristolDir()})" +
                         (fresh.Count > 0 ? $". Новых, которых нет в списке программы: {fresh.Count}" : "");
    }

    void PLog(string s)
    {
        if (IsDisposed || !IsHandleCreated) return;
        BeginInvoke(() => tbPLog.AppendText(s + Environment.NewLine));
    }

    void PProgress(int n, int t)
    {
        if (IsDisposed || !IsHandleCreated) return;
        BeginInvoke(() =>
        {
            pbP.Maximum = Math.Max(1, t); pbP.Value = Math.Min(pbP.Maximum, n);
            lblP.Text = $"Категорий: {n} / {t}";
        });
    }

    void SetParserBusy(bool busy)
    {
        btnPStart.Enabled = !busy; btnPStop.Enabled = busy;
        cbPNet.Enabled = clbPCats.Enabled = btnPAll.Enabled = btnPNone.Enabled = btnPRefresh.Enabled = !busy;
    }

    void LoadParserSettings()
    {
        cbPNet.SelectedIndex = saved.GetValueOrDefault("pNet", "0") == "1" ? 1 : 0;
        tbPDir.Text = saved.GetValueOrDefault("pDir", "");
        tbPOut.Text = saved.GetValueOrDefault("pOut", "");
        chkPShow.Checked = saved.GetValueOrDefault("pShow", "0") == "1";
        FillParserCats();
    }

    void SaveParserSettings()
    {
        saved["pNet"] = cbPNet.SelectedIndex.ToString();
        saved["pDir"] = tbPDir.Text.Trim();
        saved["pOut"] = tbPOut.Text.Trim();
        saved["pShow"] = chkPShow.Checked ? "1" : "0";
    }

    async Task RunParser()
    {
        bool br = ParserIsBristol;
        var ids = clbPCats.CheckedItems.Cast<CatItem>().Select(i => i.Id).ToList();
        if (ids.Count == 0) { MessageBox.Show(br ? "Нет файлов выбранных категорий — соберите их кнопкой в браузере." : "Отметьте категории."); return; }
        var opts = new ParseOptions(br ? "bristol" : "kb", ids, chkPShow.Checked);
        string dir = OutDir();
        try { Directory.CreateDirectory(dir); }
        catch (Exception ex) { MessageBox.Show("Не удалось создать папку результата: " + ex.Message); return; }
        string path = Path.Combine(dir, $"{(br ? "Bristol" : "KB")}_Petropavlovsk_{DateTime.Now:yyyy-MM-dd_HH-mm}.xlsx");
        SaveSettings();

        bool remote = cbRole.SelectedIndex == 2;
        if (!remote && !ParserRunner.Gate.Wait(0)) { MessageBox.Show("Сбор уже идёт. Дождитесь окончания."); return; }
        pCts = new CancellationTokenSource();
        SetParserBusy(true);
        tbPLog.Clear(); pbP.Value = 0; lblP.Text = remote ? "Связь с сервером…" : "Запуск…";
        try
        {
            var (xlsx, summary) = remote
                ? await RunParserRemote(opts, br)
                : await Task.Run(() => ParserRunner.Run(opts, br ? BristolDir() : null, PLog, PProgress, pCts.Token));
            await File.WriteAllBytesAsync(path, xlsx);
            lblP.Text = $"{summary}\nСохранено: {path}";
            PLog("Готово: " + path);
        }
        catch (ParseException ex) { lblP.Text = "Ошибка: " + ex.Message; MessageBox.Show(ex.Message, "Парсер сетей"); }
        catch (Exception ex)
        {
            LogError("парсер сетей", ex);
            lblP.Text = "Ошибка: " + ex.GetBaseException().Message;
            MessageBox.Show(ex.GetBaseException().Message, "Парсер сетей");
        }
        finally
        {
            if (!remote) ParserRunner.Gate.Release();
            pRemoteId = "";
            SetParserBusy(false);
        }
    }

    // Мягкая остановка: собранное сохраняется. На сервере — через запрос отмены, здесь — токен.
    async Task StopParser()
    {
        btnPStop.Enabled = false;
        pCts?.Cancel();
        if (pRemoteId.Length == 0) return;
        try
        {
            using var http = Client.Make(tbServer.Text, tbKey.Text);
            await Client.Text(await http.PostAsync($"job/{pRemoteId}/cancel", null));
        }
        catch (Exception ex) { PLog("Не удалось остановить на сервере: " + ex.Message); }
    }

    // Задание на сервер: параметры (и файлы Бристоля) в zip → сервер собирает → Excel возвращается сюда.
    async Task<(byte[] Xlsx, string Summary)> RunParserRemote(ParseOptions opts, bool br)
    {
        var (ok, text) = await Client.Test(tbServer.Text, tbKey.Text);
        if (!ok) throw new ParseException(text);
        using var http = Client.Make(tbServer.Text, tbKey.Text);

        string zip = Path.Combine(Path.GetTempPath(), "PriceTagOcr-parse-" + Guid.NewGuid().ToString("N") + ".zip");
        string id;
        try
        {
            int files = 0;
            using (var z = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                using (var w = new StreamWriter(z.CreateEntry("options.json").Open())) w.Write(JsonSerializer.Serialize(opts));
                if (br)
                    foreach (var f in BristolParser.LoadFiles(BristolDir()).Values.Where(f => opts.Categories?.Contains(f.Id) ?? true))
                    {
                        z.CreateEntryFromFile(f.Path, "bristol/" + System.IO.Path.GetFileName(f.Path), CompressionLevel.Optimal);
                        files++;
                    }
            }
            if (br && files == 0) throw new ParseException("Нет файлов bristol_*.json для отправки на сервер.");
            lblP.Text = "Отправка задания на сервер…";
            await using var fs = File.OpenRead(zip);
            var content = new StreamContent(fs);
            content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/zip");
            id = JsonDocument.Parse(await Client.Text(await http.PostAsync("parse", content))).RootElement.GetProperty("id").GetString()!;
        }
        finally { try { File.Delete(zip); } catch { } }

        pRemoteId = id;
        string lastLine = "";
        while (true)
        {
            await Task.Delay(1500);
            var st = JsonSerializer.Deserialize<JobStatus>(await Client.Text(await http.GetAsync($"job/{id}")), Net.Json)!;
            PProgress(st.Done, st.Total);
            if (st.Message != lastLine && st.State == "running") { lastLine = st.Message; PLog("Сервер: " + st.Message); }
            if (st.State == "done")
            {
                var resp = await http.GetAsync($"job/{id}/result");
                if (!resp.IsSuccessStatusCode) await Client.Text(resp);
                return (await resp.Content.ReadAsByteArrayAsync(), st.Message);
            }
            if (st.State == "error") throw new ParseException("Ошибка на сервере: " + st.Message);
            if (st.State == "cancelled") throw new ParseException("Отменено на сервере");
        }
    }
}
