using System.IO.Compression;
using System.Text.Json;

// Вкладка «Парсер сетей»: сбор цен «Красное&Белое» и «Бристоль» (Петропавловск-Камчатский) в Excel.
// Режим берётся из блока «Работа в сети» первой вкладки: на этом ПК / сервер — сбор здесь,
// клиент — задание уходит на сервер (браузер нужен только там), Excel сохраняется на клиенте.
partial class MainForm
{
    readonly SegControl cbPNet = new();
    readonly ChipList chipsP = new();
    readonly Panel chipHost = new() { AutoScroll = true, BackColor = Color.White };
    readonly ComboBox cbPThreads = new() { DropDownStyle = ComboBoxStyle.DropDownList };
    FlowLayoutPanel? rowPThreads;
    readonly Button btnPAll = new() { Text = "Выбрать все" };
    readonly Button btnPNone = new() { Text = "Снять все" };
    readonly Button btnPRefresh = new() { Text = "Обновить категории" };
    readonly CheckBox chkPShow = new() { Text = "Показывать окно браузера (если сайт не открывается без него)", AutoSize = true };
    readonly CheckBox chkPAuto = new() { Text = "Собирать автоматически (экспериментально, без кнопки в браузере)", AutoSize = true };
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
    readonly Panel logHost = new() { BackColor = ColorTranslator.FromHtml("#14202B") };
    readonly TextBox tbPLog = new() { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Tag = "log" };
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
        TableLayoutPanel Grid(int cols) => new() { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = cols, Margin = Padding.Empty };
        GroupBox Box(string title, Control inner)
        {
            var g = new CardBox { Text = title, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill,
                                  Padding = new Padding(S(8), S(4), S(8), S(6)), Margin = new Padding(0, 0, 0, S(12)) };
            inner.Location = new Point(S(8), S(22));
            g.Controls.Add(inner);
            return g;
        }
        void Fix(Control c, int w) { c.Width = S(w); c.Margin = new Padding(S(3)); }
        void Btn(Button b) { b.AutoSize = true; b.MinimumSize = new Size(S(110), S(32)); b.Margin = new Padding(S(3)); }

        cbPNet.Items.AddRange(new object[] { "Красное&Белое", "Бристоль" });
        cbPNet.SelectedIndex = 0;
        cbPThreads.Items.AddRange(new object[] { "1", "2", "3", "4" });
        cbPThreads.SelectedIndex = 1;
        Fix(cbPThreads, 60);
        rowPThreads = Row(L("Потоки:"), cbPThreads, new Label { Text = "2 — безопасно; больше — быстрее, но сайт может блокировать", AutoSize = true, ForeColor = Color.DimGray, Margin = new Padding(S(3), S(6), S(3), S(3)) });
        cbPNet.Width = S(500); cbPNet.Margin = new Padding(S(3));
        Fix(tbPDir, 330); Fix(tbPOut, 340);
        foreach (var b in new[] { btnPAll, btnPNone, btnPRefresh, btnPDir, btnPScan, btnPBookmark, btnPOut }) Btn(b);
        btnPBookmark.Tag = "outline";
        btnPStart.Height = S(40); btnPStart.Width = S(150); btnPStart.Margin = new Padding(S(3), S(2), S(3), S(6));
        btnPStop.Height = S(40); btnPStop.Width = S(100); btnPStop.Margin = new Padding(S(3), S(2), S(3), S(6));

        chipHost.Size = new Size(S(500), S(230)); chipHost.Margin = new Padding(S(3));
        chipsP.Location = Point.Empty; chipsP.Width = S(500) - SystemInformation.VerticalScrollBarWidth;
        chipHost.Controls.Add(chipsP);

        pbP.Size = new Size(S(460), S(16)); pbP.Margin = new Padding(S(3));
        lblP.AutoSize = true; lblP.MaximumSize = new Size(S(460), 0); lblP.Margin = new Padding(S(3));
        lblPFiles.MaximumSize = new Size(S(440), 0); lblPFiles.Margin = new Padding(S(3));
        logHost.Size = new Size(S(460), S(170)); logHost.Margin = new Padding(S(3)); logHost.Padding = new Padding(S(10));
        tbPLog.Dock = DockStyle.Fill; tbPLog.BorderStyle = BorderStyle.None;
        tbPLog.BackColor = logHost.BackColor; tbPLog.ForeColor = ColorTranslator.FromHtml("#C9D3DD");
        tbPLog.Font = new Font("Consolas", 9f);
        logHost.Controls.Add(tbPLog);

        var what = Grid(1);
        what.Controls.Add(cbPNet, 0, 0);
        what.Controls.Add(chkPShow, 0, 1);
        what.Controls.Add(rowPThreads, 0, 2);
        what.Controls.Add(chipHost, 0, 3);
        what.Controls.Add(Row(btnPAll, btnPNone, btnPRefresh), 0, 4);

        var br = Grid(1);
        chkPAuto.MaximumSize = new Size(S(440), 0); chkPAuto.Margin = new Padding(S(3), S(3), S(3), S(8));
        br.Controls.Add(chkPAuto, 0, 0);
        br.Controls.Add(Row(tbPDir, btnPDir), 0, 1);
        br.Controls.Add(Row(btnPBookmark, btnPScan), 0, 2);
        br.Controls.Add(lblPFiles, 0, 3);
        br.Controls.Add(new Label
        {
            AutoSize = true, MaximumSize = new Size(S(440), 0), ForeColor = Color.DimGray, Margin = new Padding(S(3)),
            Text = "Сайт Бристоля блокирует автосбор. Один раз добавьте «Кнопку для браузера» на панель закладок (Firefox), " +
                   "затем на bristol.ru выберите Петропавловск-Камчатский, откройте категорию и нажмите закладку — " +
                   "файл bristol_*.json сохранится в «Загрузки». Повторите для нужных категорий и нажмите «Старт».",
        }, 0, 4);
        gbBristol = Box("Бристоль — файлы, сохранённые кнопкой", br);

        var run = Grid(1);
        run.Controls.Add(Row(btnPStart, btnPStop), 0, 0);
        run.Controls.Add(pbP, 0, 1);
        run.Controls.Add(lblP, 0, 2);
        run.Controls.Add(logHost, 0, 3);

        var left = Grid(1);
        left.Controls.Add(Box("Что собирать", what), 0, 0);
        left.Controls.Add(Box("Куда сохранить", Row(tbPOut, btnPOut)), 0, 1);
        left.Margin = new Padding(0, 0, S(14), 0);
        var right = Grid(1);
        right.Controls.Add(gbBristol, 0, 0);
        right.Controls.Add(Box("Ход сбора", run), 0, 1);

        var root = Grid(2);
        root.Controls.Add(left, 0, 0);
        root.Controls.Add(right, 1, 0);
        return root;
    }

    void InitParserTab()
    {
        cbPNet.SelectedIndexChanged += (_, _) => FillParserCats();
        chkPAuto.CheckedChanged += (_, _) => FillParserCats();
        btnPAll.Click += (_, _) => chipsP.SetAll(true);
        btnPNone.Click += (_, _) => chipsP.SetAll(false);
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
        chkPShow.Visible = !br || chkPAuto.Checked;
        foreach (Control c in new Control[] { tbPDir, btnPDir, btnPScan, btnPBookmark }) c.Enabled = !chkPAuto.Checked;
        btnPRefresh.Visible = !br;
        if (rowPThreads != null) rowPThreads.Visible = !br;
        chipsP.Items.Clear();
        foreach (var c in br ? BristolParser.Categories : KbParser.Categories) chipsP.Items.Add(new ChipItem(c.Id, c.Title));
        if (!br)
            foreach (var c in SavedNewKbCats()) chipsP.Items.Add(new ChipItem(c.Id, c.Title) { IsNew = true });
        chipsP.Rebuild();
        if (br) ScanBristol();
    }

    // Какие категории Бристоля уже сохранены кнопкой: у найденных — число товаров, отмечены только они.
    // Файлы категорий, которых нет в списке программы, добавляются с пометкой «новая».
    void ScanBristol()
    {
        if (!ParserIsBristol) return;
        bool auto = chkPAuto.Checked;
        chipsP.Items.RemoveAll(i => i.IsNew);
        if (auto)
        {
            foreach (var it in chipsP.Items) { it.Suffix = ""; it.Checked = true; }
            chipsP.Rebuild();
            lblPFiles.Text = "Автосбор: запускается ваш обычный Chrome (Edge) под управлением программы. При первом запуске включите «Показывать окно браузера» и выберите в нём город Петропавловск-Камчатский (запомнится). Если сайт не пускает — снимите галку и используйте кнопку.";
            return;
        }
        var found = BristolParser.LoadFiles(BristolDir());
        foreach (var it in chipsP.Items)
        {
            bool has = found.TryGetValue(it.Id, out var ff);
            it.Suffix = has ? $" · {ff!.Count}" : " · нет файла";
            it.Checked = has;
        }
        var builtin = BristolParser.Categories.Select(c => c.Id).ToHashSet();
        var fresh = found.Values.Where(x => !builtin.Contains(x.Id)).OrderBy(x => x.Title).ToList();
        foreach (var x in fresh) chipsP.Items.Add(new ChipItem(x.Id, x.Title) { IsNew = true, Suffix = $" · {x.Count} — новая" });
        chipsP.Rebuild();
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
        cbPNet.Enabled = chkPAuto.Enabled = cbPThreads.Enabled = chipsP.Enabled = btnPAll.Enabled = btnPNone.Enabled = btnPRefresh.Enabled = !busy;
    }

    void LoadParserSettings()
    {
        cbPNet.SelectedIndex = saved.GetValueOrDefault("pNet", "0") == "1" ? 1 : 0;
        tbPDir.Text = saved.GetValueOrDefault("pDir", "");
        tbPOut.Text = saved.GetValueOrDefault("pOut", "");
        chkPShow.Checked = saved.GetValueOrDefault("pShow", "0") == "1";
        chkPAuto.Checked = saved.GetValueOrDefault("pAuto", "0") == "1";
        cbPThreads.SelectedIndex = int.TryParse(saved.GetValueOrDefault("pThreads", "2"), out var th) && th is >= 1 and <= 4 ? th - 1 : 1;
        FillParserCats();
    }

    void SaveParserSettings()
    {
        saved["pNet"] = cbPNet.SelectedIndex.ToString();
        saved["pDir"] = tbPDir.Text.Trim();
        saved["pOut"] = tbPOut.Text.Trim();
        saved["pShow"] = chkPShow.Checked ? "1" : "0";
        saved["pAuto"] = chkPAuto.Checked ? "1" : "0";
        saved["pThreads"] = (cbPThreads.SelectedIndex + 1).ToString();
    }

    async Task RunParser()
    {
        bool br = ParserIsBristol, auto = br && chkPAuto.Checked;
        var ids = chipsP.Items.Where(i => i.Checked).Select(i => i.Id).ToList();
        if (ids.Count == 0) { MessageBox.Show(br && !auto ? "Нет файлов выбранных категорий — соберите их кнопкой в браузере." : "Отметьте категории."); return; }
        var opts = new ParseOptions(auto ? "bristol-auto" : br ? "bristol" : "kb", ids, chkPShow.Checked, cbPThreads.SelectedIndex + 1);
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
                ? await RunParserRemote(opts, br && !auto)
                : await Task.Run(() => ParserRunner.Run(opts, br && !auto ? BristolDir() : null, PLog, PProgress, pCts.Token));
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

    // Задание на сервер: параметры (и файлы Бристоля) в zip → сервер собирает → результат возвращается сюда.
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
