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
        // Одна копия программы: повторный запуск просто открывает уже работающую (из трея).
        using var single = new Mutex(true, "PriceTagOcr_single_instance", out bool first);
        if (!first)
        {
            try { EventWaitHandle.OpenExisting(ShowEvent).Set(); } catch { }
            return;
        }
        using var show = new EventWaitHandle(false, EventResetMode.AutoReset, ShowEvent);
        ApplicationConfiguration.Initialize();
        var form = new MainForm(startHidden: args.Contains("--tray"));
        var t = new Thread(() => { while (show.WaitOne()) try { form.BeginInvoke(form.ShowFromTray); } catch { } }) { IsBackground = true };
        t.Start();
        Application.Run(form);
    }

    const string ShowEvent = "PriceTagOcr_show_window";
}

// Иконка программы (вшита в exe) — для окон и значка в трее.
static class AppIcon
{
    static Icon? icon;
    public static Icon Get()
    {
        if (icon != null) return icon;
        try
        {
            using var s = typeof(AppIcon).Assembly.GetManifestResourceStream("app.ico");
            icon = s != null ? new Icon(s) : SystemIcons.Application;
        }
        catch { icon = SystemIcons.Application; }
        return icon;
    }
}

// Рамка ценника на фото (в координатах изображения) — для повторного распознавания и окна проверки.
record Bx(double L, double T, double R, double B);
// Assort — ценник «в ассортименте»; Card — на фото есть цена по карте (отправляется на проверку).
record Row(string File, string Name, decimal? Price, string Code, Bx? Box = null, string? FullPath = null, double AnchorH = 0,
           bool Assort = false, bool Card = false, string Ean = "", bool Doubt = false, string Why = "");
record Chain(string Name, int Col);
record ChainRows(Chain Chain, List<Row> Rows);

partial class MainForm : Form
{
    internal static readonly string SettingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "PriceTagOcr", "settings.json");

    readonly TextBox tbTpl = new() { Dock = DockStyle.Fill, PlaceholderText = "Файл хаммеры.xlsx" };
    readonly TextBox tbIn = new() { Dock = DockStyle.Fill, PlaceholderText = "Папка с фото (все сети вместе)" };
    readonly TextBox tbOut = new() { Dock = DockStyle.Fill, PlaceholderText = "Куда сохранить результат (.xlsx)" };
    readonly Button btnTpl = new() { Text = "Файл хаммеры…", Dock = DockStyle.Fill };
    readonly Button btnIn = new() { Text = "Папка с фото…", Dock = DockStyle.Fill };
    readonly ComboBox cbFolders = new() { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill };
    string commonDir = "";                                  // одна общая папка
    Dictionary<string, string> chainFolders = new();        // сеть (заголовок Лист2) → папка
    readonly Button btnOut = new() { Text = "Сохранить в…", Dock = DockStyle.Fill };
    readonly Button btnStart = new() { Text = "Старт", Dock = DockStyle.Fill };
    readonly CheckBox chkDate = new() { Text = "Только фото начиная с даты:", AutoSize = true, Anchor = AnchorStyles.Left };
    readonly DateTimePicker dtp = new() { Format = DateTimePickerFormat.Short, Width = 110 };
    readonly CheckBox chkAutoUpd = new() { Text = "Проверять обновления при запуске", AutoSize = true, Checked = true };
    readonly CheckBox chkAutostart = new() { Text = "Запускать вместе с Windows", AutoSize = true };
    readonly CheckBox chkReview = new() { Text = "Проверять сомнительные перед сохранением", AutoSize = true, Checked = true };
    readonly SegControl cbRole = new();
    readonly TextBox tbServer = new() { Width = 190, PlaceholderText = "IP сервера, напр. 192.168.1.10" };
    readonly TextBox tbKey = new() { Width = 120, PlaceholderText = "Ключ доступа" };
    readonly Button btnTest = new() { Text = "Проверить связь" };
    readonly Label lblSrv = new() { AutoSize = true, Margin = new Padding(6, 7, 3, 0), ForeColor = Color.DimGray };
    readonly CheckBox chkPics = new() { Text = "Фото ценников в листах результата", AutoSize = true, Checked = true, Anchor = AnchorStyles.Left };
    readonly CheckBox chkTodo = new() { Text = "Лист «Доснять» (товары без цены)", AutoSize = true, Checked = true, Anchor = AnchorStyles.Left };
    readonly ComboBox cbMode = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 300 };
    readonly CheckBox chkVlm = new() { Text = "Нейросеть (Ollama):", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(30, 3, 3, 3) };
    readonly ComboBox cbVlm = new() { DropDownStyle = ComboBoxStyle.DropDown, Width = 220 };
    readonly Button btnVlmOff = new() { Text = "Выгрузить нейросеть", AutoSize = true, Margin = new Padding(6, 1, 3, 1) };
    readonly TextBox tbToken = new() { Dock = DockStyle.Fill, UseSystemPasswordChar = true,
        PlaceholderText = "Токен GitHub (нужен, только если репозиторий приватный)" };
    readonly Button btnUpd = new() { Text = "Обновления", Dock = DockStyle.Fill };
    readonly ThemedProgress pb = new() { Dock = DockStyle.Fill };
    // вкладка «Проверка цен по ссылкам»
    readonly TabControl tabs = new();
    readonly TextBox tbChkIn = new() { PlaceholderText = "Файл с ценами и ссылками на фото (.xlsx)" };
    readonly TextBox tbChkOut = new() { PlaceholderText = "Куда сохранить проверенный файл" };
    readonly Button btnChkIn = new() { Text = "Выбрать…" };
    readonly Button btnChkOut = new() { Text = "Выбрать…" };
    readonly Button btnCheck = new() { Text = "Проверить цены" };
    readonly ThemedProgress pbChk = new();
    readonly StatTiles tiles = new();
    readonly Label lblChk = new() { Text = "Готов" };
    readonly Label lbl = new() { Dock = DockStyle.Fill, Text = "Готов", TextAlign = ContentAlignment.MiddleLeft };
    Dictionary<string, string> saved = new();

    readonly NotifyIcon tray = new() { Text = "Ценники → Excel", Visible = true };
    bool exiting, hiddenOnce;
    readonly bool startHidden;

    public void ShowFromTray()
    {
        Show();
        ShowInTaskbar = true;
        if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
        Activate();
    }

    void ExitApp()
    {
        exiting = true;
        Close();
    }

    public MainForm(bool startHidden = false)
    {
        this.startHidden = startHidden;
        Icon = AppIcon.Get();
        tray.Icon = AppIcon.Get();
        var menu = new ContextMenuStrip();
        menu.Items.Add("Открыть", null, (_, _) => ShowFromTray());
        menu.Items.Add("Выгрузить нейросеть", null, async (_, _) => { try { await Vlm.UnloadAll(); } catch { } });
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add("Выход", null, (_, _) => ExitApp());
        tray.ContextMenuStrip = menu;
        tray.DoubleClick += (_, _) => ShowFromTray();
        if (startHidden) { ShowInTaskbar = false; WindowState = FormWindowState.Minimized; }
        Load += (_, _) => { if (this.startHidden) BeginInvoke(() => { Hide(); WindowState = FormWindowState.Normal; }); };
        Text = $"Ценники → Excel  v{Updater.Current.ToString(3)}";
        StartPosition = FormStartPosition.CenterScreen;
        BuildLayout();

        btnTpl.Click += (_, _) =>
        {
            using var d = new OpenFileDialog { Filter = "Excel|*.xlsx" };
            if (d.ShowDialog() == DialogResult.OK) tbTpl.Text = d.FileName;
        };
        btnIn.Click += (_, _) =>
        {
            if (cbFolders.SelectedIndex == 0)
            {
                using var d = new FolderBrowserDialog();
                if (d.ShowDialog() == DialogResult.OK) tbIn.Text = d.SelectedPath;
                return;
            }
            string tpl = tbTpl.Text.Trim();
            if (!File.Exists(tpl)) { MessageBox.Show("Сначала выберите файл хаммеры.xlsx — список сетей берётся из Лист2."); return; }
            List<string> chains;
            try { using var wb = OpenShared(tpl); chains = ReadChains(wb).Select(c => c.Name).ToList(); }
            catch (Exception ex) { MessageBox.Show("Не удалось прочитать сети из Лист2: " + ex.Message); return; }
            using var f = new ChainFoldersForm(chains, chainFolders);
            if (f.ShowDialog(this) == DialogResult.OK) { chainFolders = f.Result; UpdateFolderUi(); SaveSettings(); }
        };
        cbFolders.SelectedIndexChanged += (_, _) => UpdateFolderUi();
        tbIn.TextChanged += (_, _) => { if (cbFolders.SelectedIndex == 0) commonDir = tbIn.Text.Trim(); };
        btnOut.Click += (_, _) =>
        {
            using var d = new SaveFileDialog { Filter = "Excel|*.xlsx", FileName = "ценники.xlsx" };
            if (d.ShowDialog() == DialogResult.OK) tbOut.Text = d.FileName;
        };
        btnStart.Click += async (_, _) => await Run();
        btnVlmOff.Click += async (_, _) =>
        {
            btnVlmOff.Enabled = false;
            // клиент — выгрузить на сервере
            if (cbRole.SelectedIndex == 2)
            {
                try
                {
                    using var http = Client.Make(tbServer.Text, tbKey.Text);
                    http.Timeout = TimeSpan.FromSeconds(20);
                    var t = await Client.Text(await http.PostAsync("vlm/unload", new StringContent("")));
                    lbl.Text = JsonDocument.Parse(t).RootElement.GetProperty("message").GetString();
                }
                catch (Exception ex) { lbl.Text = ex.Message.Replace("Сервер: 409 ", ""); if (!ex.Message.Contains("409")) lbl.Text = "Не удалось связаться с сервером: " + ex.Message; }
                finally { btnVlmOff.Enabled = true; }
                return;
            }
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

        try
        {
            chkAutostart.Checked = Autostart.IsOn();
            if (chkAutostart.Checked && Updater.CanSelfUpdate) Autostart.Set(true); // обновить путь и запуск в трее
        }
        catch { }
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
        // Крестик — свернуть в трей (сервер и всё остальное продолжают работать). Выход — через меню значка в трее.
        FormClosing += (_, e) =>
        {
            SaveSettings();
            if (!exiting && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                if (!hiddenOnce)
                {
                    hiddenOnce = true;
                    tray.ShowBalloonTip(4000, "Ценники → Excel",
                        Server.Running ? "Программа свёрнута в трей и продолжает работать сервером. Выход — правой кнопкой по значку."
                                       : "Программа свёрнута в трей. Открыть — двойной щелчок по значку, выход — правой кнопкой.", ToolTipIcon.Info);
                }
                return;
            }
            Server.Stop();
            tray.Visible = false;
            tray.Dispose();
        };
        Server.Info += msg => { if (IsHandleCreated) BeginInvoke(() => lbl.Text = msg); };
        chkVlm.CheckedChanged += (_, _) => UpdateServerVlm();
        cbVlm.TextChanged += (_, _) => UpdateServerVlm();
        tbKey.TextChanged += (_, _) => Server.Key = tbKey.Text.Trim();
        cbRole.SelectedIndexChanged += (_, _) => ApplyRole();
        InitCheckTab();
        InitParserTab();
        btnTest.Click += async (_, _) =>
        {
            btnTest.Enabled = false;
            try
            {
                // сервер проверяет сам себя (порт открыт и ключ верный); клиент — связь с сервером по сети
                bool self = cbRole.SelectedIndex == 1;
                if (self && !Server.Running) { MessageBox.Show("Сервер не запущен. Выберите режим «Сервер для других ПК»."); return; }
                lbl.Text = "Проверка связи…";
                var (ok, text) = await Client.Test(self ? "127.0.0.1" : tbServer.Text, tbKey.Text);
                if (self && ok) text = "Сервер работает и принимает задания.\nНа клиенте укажите: " +
                                       string.Join(" или ", Net.LocalIPs()) + $" (порт {Net.DefaultPort}) и ключ {tbKey.Text.Trim()}.\n" +
                                       "Если клиент всё равно не подключается — проверьте брандмауэр на этом ПК.";
                lbl.Text = ok ? "Связь с сервером есть" : "Нет связи с сервером";
                MessageBox.Show(this, text, "Проверка связи", MessageBoxButtons.OK, ok ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            }
            finally { btnTest.Enabled = cbRole.SelectedIndex != 0; }
        };
        UpdateServerVlm();
        ApplyRole();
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

    // ---------- разметка окна ----------
    // Всё на автоподборе размеров, ширины пересчитываются под масштаб экрана (125–200%),
    // окно фиксированного размера ровно под содержимое.
    void BuildLayout()
    {
        float k = DeviceDpi / 96f;
        int S(int v) => (int)Math.Round(v * k);
        SuspendLayout();
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(S(8));

        Label L(string t) => new() { Text = t, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(S(3), S(4), S(6), S(4)) };
        FlowLayoutPanel Row(params Control[] cs)
        {
            var f = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Margin = Padding.Empty, Anchor = AnchorStyles.Left };
            foreach (var c in cs) { if (c.Anchor == (AnchorStyles.Top | AnchorStyles.Left)) c.Anchor = AnchorStyles.Left; f.Controls.Add(c); }
            return f;
        }
        TableLayoutPanel Grid(int cols) => new() { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = cols, Margin = Padding.Empty };
        GroupBox Box(string title, Control inner)
        {
            var g = new CardBox { Text = title, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill,
                                   Padding = new Padding(S(8), S(4), S(8), S(6)), Margin = new Padding(0, 0, 0, S(6)) };
            inner.Location = new Point(S(8), S(20));
            g.Controls.Add(inner);
            return g;
        }
        void Fix(Control c, int w) { c.Dock = DockStyle.None; c.Width = S(w); c.Anchor = AnchorStyles.Left; c.Margin = new Padding(S(3)); }
        void Btn(Button b) { b.Dock = DockStyle.None; b.AutoSize = true; b.MinimumSize = new Size(S(130), 0); b.Anchor = AnchorStyles.Left; b.Margin = new Padding(S(3)); }

        const int field = 560, fld = 300;
        Fix(tbTpl, fld); Fix(tbOut, fld); Fix(cbFolders, fld); Fix(tbIn, fld);
        Btn(btnTpl); Btn(btnIn); Btn(btnOut); Btn(btnUpd);
        btnTpl.Text = "Выбрать…"; btnOut.Text = "Выбрать…";
        Fix(dtp, 120); Fix(cbMode, fld); Fix(cbVlm, 200); Fix(cbRole, fld); Fix(tbServer, 130); Fix(tbKey, 90); Fix(tbToken, 260);
        btnVlmOff.AutoSize = true; btnVlmOff.Margin = new Padding(S(3));
        lblSrv.MaximumSize = new Size(S(440), 0); lblSrv.Margin = new Padding(S(3));

        cbFolders.Items.AddRange(new object[] { "Одна папка для всех сетей", "Отдельная папка для каждой сети" });
        cbFolders.SelectedIndex = 0;
        cbMode.Items.AddRange(new object[] { "Обычное распознавание", "Точный режим — только для проблемных фото", "Точный режим — для всех фото (медленно)" });
        cbMode.SelectedIndex = 1;
        cbRole.Items.AddRange(new object[] { "На этом ПК", "Сервер", "Клиент" });
        cbRole.SelectedIndex = 0;

        var files = Grid(3);
        files.Controls.Add(L("Шаблон:"), 0, 0); files.Controls.Add(tbTpl, 1, 0); files.Controls.Add(btnTpl, 2, 0);
        files.Controls.Add(L("Фото:"), 0, 1); files.Controls.Add(tbIn, 1, 1); files.Controls.Add(btnIn, 2, 1);
        files.Controls.Add(cbFolders, 1, 2);
        files.Controls.Add(L("Результат:"), 0, 3); files.Controls.Add(tbOut, 1, 3); files.Controls.Add(btnOut, 2, 3);
        files.Controls.Add(Row(chkDate, dtp), 1, 4);

        var rec = Grid(2);
        rec.Controls.Add(L("Точность:"), 0, 0); rec.Controls.Add(cbMode, 1, 0);
        chkVlm.Margin = new Padding(S(3), S(4), S(6), S(4)); chkVlm.Anchor = AnchorStyles.Left;
        rec.Controls.Add(chkVlm, 0, 1); rec.Controls.Add(Row(cbVlm, btnVlmOff), 1, 1);
        var opts = Grid(1);
        foreach (var c in new Control[] { chkReview, chkTodo, chkPics }) { c.Margin = new Padding(S(3), S(2), S(3), S(2)); opts.Controls.Add(c); }
        rec.Controls.Add(opts, 0, 2); rec.SetColumnSpan(opts, 2);

        var net = Grid(2);
        net.Controls.Add(L("Режим:"), 0, 0); net.Controls.Add(cbRole, 1, 0);
        btnTest.AutoSize = true; btnTest.Margin = new Padding(S(6), S(3), S(3), S(3));
        net.Controls.Add(L("Сервер:"), 0, 1); net.Controls.Add(Row(tbServer, L("Ключ:"), tbKey, btnTest), 1, 1);
        net.Controls.Add(lblSrv, 1, 2);

        var app = Grid(1);
        app.Controls.Add(Row(chkAutoUpd, chkAutostart), 0, 0);
        app.Controls.Add(Row(tbToken, btnUpd), 0, 1);

        btnStart.Dock = DockStyle.Fill; btnStart.Height = S(40); btnStart.Margin = new Padding(0, S(2), 0, S(8));
        btnStart.Font = new Font(Font.FontFamily, Font.Size + 1.5f, FontStyle.Bold);
        pb.Dock = DockStyle.Fill; pb.Height = S(16); pb.Margin = new Padding(0, 0, 0, S(6));
        lbl.Dock = DockStyle.Fill; lbl.AutoSize = false; lbl.Height = S(44); lbl.TextAlign = ContentAlignment.TopLeft; lbl.Margin = Padding.Empty;
        tiles.Dock = DockStyle.Fill; tiles.Height = S(58); tiles.Margin = new Padding(0, S(4), 0, 0);
        var run = Grid(1);
        run.MinimumSize = new Size(S(470), 0);
        run.Controls.Add(btnStart, 0, 0);
        run.Controls.Add(pb, 0, 1);
        run.Controls.Add(lbl, 0, 2);
        run.Controls.Add(tiles, 0, 3);

        var left = Grid(1);
        left.Controls.Add(Box("Файлы", files), 0, 0);
        left.Controls.Add(Box("Распознавание", rec), 0, 1);
        left.Margin = new Padding(0, 0, S(14), 0);
        var right = Grid(1);
        right.Controls.Add(Box("Работа в сети", net), 0, 0);
        right.Controls.Add(Box("Ход работы", run), 0, 1);
        right.Controls.Add(Box("Программа", app), 0, 2);
        var root = Grid(2);
        root.Controls.Add(left, 0, 0);
        root.Controls.Add(right, 1, 0);

        // --- вкладка «Проверка цен по ссылкам» ---
        Fix(tbChkIn, field); Fix(tbChkOut, field); Btn(btnChkIn); Btn(btnChkOut);
        var cf = Grid(3);
        cf.Controls.Add(L("Файл:"), 0, 0); cf.Controls.Add(tbChkIn, 1, 0); cf.Controls.Add(btnChkIn, 2, 0);
        cf.Controls.Add(L("Сохранить:"), 0, 1); cf.Controls.Add(tbChkOut, 1, 1); cf.Controls.Add(btnChkOut, 2, 1);
        var note = new Label
        {
            AutoSize = true, MaximumSize = new Size(S(760), 0), Margin = new Padding(S(3), S(6), S(3), S(3)), ForeColor = Color.DimGray,
            Text = "Пары «Цена рег.» + «ссылка на фото» находятся по заголовкам у всех сетей, пустые пропускаются. " +
                   "Цена на фото: новая, не зачёркнутая, розничная, без карты, со скидкой. " +
                   "Не совпало до копейки, не прочиталось или ссылка не открылась — пара ячеек заливается голубым, больше в файле ничего не меняется.\n" +
                   "Нейросеть, точность и режим (на этом ПК / клиент) — как на вкладке «Ценники → Excel»."
        };
        cf.Controls.Add(note, 0, 2); cf.SetColumnSpan(note, 3);
        btnCheck.Dock = DockStyle.Fill; btnCheck.Height = S(40); btnCheck.Margin = new Padding(0, S(2), 0, S(6)); btnCheck.Font = btnStart.Font;
        pbChk.Dock = DockStyle.Fill; pbChk.Height = S(16); pbChk.Margin = new Padding(0, 0, 0, S(4));
        lblChk.Dock = DockStyle.Fill; lblChk.AutoSize = false; lblChk.Height = S(60); lblChk.TextAlign = ContentAlignment.TopLeft; lblChk.Margin = Padding.Empty;
        var chkRoot = Grid(1);
        chkRoot.Controls.Add(Box("Проверка цен по ссылкам", cf), 0, 0);
        chkRoot.Controls.Add(btnCheck, 0, 1);
        chkRoot.Controls.Add(pbChk, 0, 2);
        chkRoot.Controls.Add(lblChk, 0, 3);

        var p1 = new TabPage("Ценники → Excel") { UseVisualStyleBackColor = true };
        var p2 = new TabPage("Проверка цен по ссылкам") { UseVisualStyleBackColor = true };
        var p3 = new TabPage("Парсер сетей") { UseVisualStyleBackColor = true };
        var parserRoot = BuildParserTab(k);
        root.Location = new Point(S(6), S(6)); chkRoot.Location = new Point(S(6), S(6)); parserRoot.Location = new Point(S(6), S(6));
        p1.Controls.Add(root); p2.Controls.Add(chkRoot); p3.Controls.Add(parserRoot);
        tabs.TabPages.Add(p1); tabs.TabPages.Add(p2); tabs.TabPages.Add(p3);
        tabs.Location = new Point(0, 0);
        Controls.Add(tabs);
        // размер вкладок — по содержимому первой (вторая подгоняется под ту же ширину)
        p1.AutoScroll = p2.AutoScroll = p3.AutoScroll = true;
        // размер окна — по самому высокому и широкому содержимому вкладок (но не больше экрана); пересчитывается при смене режимов
        fitWindow = () =>
        {
            var a = root.GetPreferredSize(Size.Empty);
            chkRoot.MinimumSize = new Size(a.Width, 0);
            var b = chkRoot.GetPreferredSize(Size.Empty);
            parserRoot.MinimumSize = new Size(a.Width, 0);
            var c = parserRoot.GetPreferredSize(Size.Empty);
            int dw = tabs.Width - tabs.DisplayRectangle.Width, dh = tabs.Height - tabs.DisplayRectangle.Height;
            var wa = Screen.FromControl(this).WorkingArea;
            int w = Math.Max(a.Width, Math.Max(b.Width, c.Width)) + S(14) + dw;
            int h = Math.Max(a.Height, Math.Max(b.Height, c.Height)) + S(14) + dh;
            tabs.Size = new Size(Math.Min(w, wa.Width - S(30)), Math.Min(h, wa.Height - S(90)));
        };
        Load += (_, _) => fitWindow();
        btnStart.Tag = btnCheck.Tag = btnPStart.Tag = "primary";
        Theme.Apply(this);
        ResumeLayout(true);
    }

    // ---------- проверка цен по ссылкам ----------
    void InitCheckTab()
    {
        btnChkIn.Click += (_, _) =>
        {
            using var d = new OpenFileDialog { Filter = "Excel (*.xlsx)|*.xlsx" };
            if (d.ShowDialog() != DialogResult.OK) return;
            tbChkIn.Text = d.FileName;
            tbChkOut.Text = Path.Combine(Path.GetDirectoryName(d.FileName)!, Path.GetFileNameWithoutExtension(d.FileName) + "_проверено.xlsx");
        };
        btnChkOut.Click += (_, _) =>
        {
            using var d = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx", FileName = Path.GetFileName(tbChkOut.Text) };
            if (d.ShowDialog() == DialogResult.OK) tbChkOut.Text = d.FileName;
        };
        btnCheck.Click += async (_, _) => await RunCheck();
    }

    async Task RunCheck()
    {
        string inP = tbChkIn.Text.Trim(), outP = tbChkOut.Text.Trim();
        if (!File.Exists(inP)) { MessageBox.Show("Выберите файл для проверки."); return; }
        if (outP.Length == 0) outP = tbChkOut.Text = Path.Combine(Path.GetDirectoryName(inP)!, Path.GetFileNameWithoutExtension(inP) + "_проверено.xlsx");
        if (Path.GetFullPath(outP).Equals(Path.GetFullPath(inP), StringComparison.OrdinalIgnoreCase))
        { MessageBox.Show("Сохраните проверенный файл под другим именем — исходный не меняется."); return; }
        SaveSettings();
        btnCheck.Enabled = false;
        try
        {
            if (cbRole.SelectedIndex == 2) { await RunRemoteCheck(inP, outP); return; }
            if (!Pipeline.Gate.Wait(0)) { MessageBox.Show("Сейчас идёт другая обработка. Подождите, пока она закончится."); return; }
            try
            {
                string? vlmModel = null;
                if (chkVlm.Checked)
                {
                    string model = string.IsNullOrWhiteSpace(cbVlm.Text) ? Vlm.DefaultModel : cbVlm.Text.Trim();
                    lblChk.Text = "Загрузка нейросети…";
                    var problem = await Pipeline.PrepareVlm(model);
                    if (problem == null) vlmModel = model;
                    else if (MessageBox.Show($"Нейросеть недоступна.\n{problem}\n\nПродолжить без неё?", "Нейросеть", MessageBoxButtons.YesNo) != DialogResult.Yes)
                    { lblChk.Text = "Готов"; return; }
                }
                lblChk.Text = "Чтение файла…";
                var mode = (OcrMode)Math.Max(0, cbMode.SelectedIndex);
                var sum = await Task.Run(() => PriceCheck.Run(inP, outP, mode, vlmModel,
                    (n, t) => BeginInvoke(() => { pbChk.Maximum = Math.Max(1, t); pbChk.Value = Math.Min(n, pbChk.Maximum); lblChk.Text = $"{n} / {t}"; })));
                lblChk.Text = $"{sum}\nСохранено: {outP}";
            }
            finally { Pipeline.Gate.Release(); }
        }
        catch (Exception ex) { lblChk.Text = "Ошибка: " + ex.GetBaseException().Message; ShowError(ex); }
        finally { btnCheck.Enabled = true; }
    }

    async Task RunRemoteCheck(string inP, string outP)
    {
        var (ok, text) = await Client.Test(tbServer.Text, tbKey.Text);
        if (!ok) { MessageBox.Show(text, "Нет связи с сервером"); return; }
        using var http = Client.Make(tbServer.Text, tbKey.Text);
        var zip = Client.PackCheck(inP, new JobOptions(Math.Max(0, cbMode.SelectedIndex), false, false, false));
        string id;
        try
        {
            lblChk.Text = "Отправка файла на сервер…";
            await using var fs = File.OpenRead(zip);
            var content = new StreamContent(fs);
            content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/zip");
            id = JsonDocument.Parse(await Client.Text(await http.PostAsync("check", content))).RootElement.GetProperty("id").GetString()!;
        }
        finally { try { File.Delete(zip); } catch { } }
        while (true)
        {
            await Task.Delay(1000);
            var st = JsonSerializer.Deserialize<JobStatus>(await Client.Text(await http.GetAsync($"job/{id}")), Net.Json)!;
            pbChk.Maximum = Math.Max(1, st.Total); pbChk.Value = Math.Min(pbChk.Maximum, st.Done);
            lblChk.Text = $"Сервер: {st.Done} / {st.Total}. {st.Message}";
            if (st.State == "done")
            {
                var resp = await http.GetAsync($"job/{id}/result");
                if (!resp.IsSuccessStatusCode) await Client.Text(resp);
                await File.WriteAllBytesAsync(outP, await resp.Content.ReadAsByteArrayAsync());
                lblChk.Text = $"{st.Message}\nСохранено: {outP}";
                return;
            }
            if (st.State == "error") throw new Exception("Ошибка на сервере: " + st.Message);
            if (st.State == "cancelled") { lblChk.Text = "Отменено на сервере"; return; }
        }
    }

    // ---------- папки с фото ----------
    void UpdateFolderUi()
    {
        bool per = cbFolders.SelectedIndex == 1;
        tbIn.ReadOnly = per;
        btnIn.Text = per ? "Папки сетей…" : "Папка с фото…";
        tbIn.Text = !per ? commonDir
            : chainFolders.Count == 0 ? "папки не выбраны — нажмите «Папки сетей…»"
            : string.Join(";  ", chainFolders.Select(kv => $"{kv.Key}: {Path.GetFileName(kv.Value.TrimEnd('\\'))}"));
    }

    // ---------- сервер / клиент ----------
    void UpdateServerVlm() =>
        Server.VlmModel = chkVlm.Checked ? (string.IsNullOrWhiteSpace(cbVlm.Text) ? Vlm.DefaultModel : cbVlm.Text.Trim()) : null;

    void ApplyRole()
    {
        int role = cbRole.SelectedIndex;
        tray.Text = role == 1 ? "Ценники → Excel — сервер" : "Ценники → Excel";
        tbServer.Enabled = role == 2;
        tbKey.Enabled = role != 0;
        btnTest.Enabled = role != 0;
        // на клиенте нейросетью управляет сервер
        chkVlm.Enabled = cbVlm.Enabled = role != 2;
        btnVlmOff.Text = role == 2 ? "Выгрузить на сервере" : "Выгрузить нейросеть";
        if (role == 1)
        {
            if (string.IsNullOrWhiteSpace(tbKey.Text)) tbKey.Text = Random.Shared.Next(100000, 999999).ToString();
            try
            {
                Server.Start(Net.DefaultPort, tbKey.Text.Trim());
                var ips = Net.LocalIPs();
                lblSrv.Text = "на клиенте укажите: " + (ips.Count > 0 ? string.Join(" или ", ips) : "IP этого ПК") + $" (порт {Net.DefaultPort})";
                lbl.Text = "Сервер запущен, ждёт задания";
            }
            catch (Exception ex)
            {
                lblSrv.Text = "";
                MessageBox.Show($"Не удалось запустить сервер на порту {Net.DefaultPort}: {ex.Message}\n\nВозможно, программа уже запущена в режиме сервера.");
            }
        }
        else
        {
            Server.Stop();
            lblSrv.Text = role == 2 ? "Нейросеть — по настройкам сервера. Точность, проверка, «Доснять» и фото в листах — по галкам на этом ПК." : "";
        }
    }

    // Задание на сервер: упаковать шаблон и фото, отправить, показывать ход, проверка — здесь, результат — сюда.
    async Task RunRemote(string tpl, List<Photo> files, int skipped)
    {
        if (string.IsNullOrWhiteSpace(tbServer.Text)) { MessageBox.Show("Укажите IP сервера."); return; }
        using var http = Client.Make(tbServer.Text, tbKey.Text);
        lbl.Text = $"Связь с сервером {http.BaseAddress}…";
        try { await Client.Text(await http.GetAsync("ping")); }
        catch (HttpRequestException ex)
        {
            MessageBox.Show($"Сервер не отвечает ({http.BaseAddress}): {ex.Message}\n\n" +
                            "Проверьте, что на сервере программа запущена в режиме «Сервер для других ПК» " +
                            $"и брандмауэр разрешает порт {Net.DefaultPort}.");
            lbl.Text = "Готов";
            return;
        }

        lbl.Text = "Упаковка фото…";
        var opts = new JobOptions(Math.Max(0, cbMode.SelectedIndex), chkTodo.Checked, chkPics.Checked, chkReview.Checked);
        var (zip, local) = await Task.Run(() => Client.Pack(tpl, files, opts));
        string id;
        try
        {
            lbl.Text = $"Отправка на сервер: {files.Count} фото, {new FileInfo(zip).Length / 1048576.0:0} МБ…";
            await using var fs = File.OpenRead(zip);
            var content = new StreamContent(fs);
            content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/zip");
            id = JsonDocument.Parse(await Client.Text(await http.PostAsync("job", content))).RootElement.GetProperty("id").GetString()!;
        }
        finally { try { File.Delete(zip); } catch { } }

        pb.Maximum = Math.Max(1, files.Count); pb.Value = 0; tiles.Set(0, files.Count);
        bool reviewed = false;
        while (true)
        {
            await Task.Delay(1000);
            var st = JsonSerializer.Deserialize<JobStatus>(await Client.Text(await http.GetAsync($"job/{id}")), Net.Json)!;
            pb.Value = Math.Min(pb.Maximum, st.Done); tiles.Set(st.Done, st.Total);
            lbl.Text = $"Сервер: {st.Done} / {st.Total} фото. {st.Message}";
            switch (st.State)
            {
                case "review" when !reviewed:
                {
                    reviewed = true;
                    var pack = JsonSerializer.Deserialize<ReviewPack>(await Client.Text(await http.GetAsync($"job/{id}/review")), Net.Json)!;
                    var items = Client.ToItems(pack, local);
                    bool ok;
                    using (var f = new ReviewForm(items, pack.Products)) ok = f.ShowDialog(this) == DialogResult.OK;
                    var dec = new DecisionPack(!ok, items.Select((it, i) => new Decision(i, it.UserChoice, it.UserPrice, it.Remember)).ToList());
                    await Client.Text(await http.PostAsync($"job/{id}/decisions",
                        new StringContent(JsonSerializer.Serialize(dec), System.Text.Encoding.UTF8, "application/json")));
                    if (!ok) { lbl.Text = "Сохранение отменено"; return; }
                    break;
                }
                case "done":
                {
                    var resp = await http.GetAsync($"job/{id}/result");
                    if (!resp.IsSuccessStatusCode) await Client.Text(resp);
                    await File.WriteAllBytesAsync(tbOut.Text.Trim(), await resp.Content.ReadAsByteArrayAsync());
                    lbl.Text = $"Готово (на сервере): фото {files.Count}, пропущено старых: {skipped}. {st.Message}";
                    return;
                }
                case "error": throw new Exception("Ошибка на сервере: " + st.Message);
                case "cancelled": lbl.Text = "Задание отменено на сервере"; return;
            }
        }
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
            tray.Visible = false;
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
        commonDir = saved.GetValueOrDefault("in", "");
        try { chainFolders = JsonSerializer.Deserialize<Dictionary<string, string>>(saved.GetValueOrDefault("chainFolders", "{}")) ?? new(); }
        catch { chainFolders = new(); }
        cbFolders.SelectedIndex = saved.GetValueOrDefault("folderMode", "0") == "1" ? 1 : 0;
        UpdateFolderUi();
        tbOut.Text = saved.GetValueOrDefault("out", "");
        chkAutoUpd.Checked = saved.GetValueOrDefault("autoUpdate", "1") == "1";
        chkReview.Checked = saved.GetValueOrDefault("review", "1") == "1";
        chkTodo.Checked = saved.GetValueOrDefault("todo", "1") == "1";
        chkPics.Checked = saved.GetValueOrDefault("pics", "1") == "1";
        tbServer.Text = saved.GetValueOrDefault("server", "");
        tbChkIn.Text = saved.GetValueOrDefault("chkIn", "");
        tbChkOut.Text = saved.GetValueOrDefault("chkOut", "");
        tbKey.Text = saved.GetValueOrDefault("key", "");
        cbRole.SelectedIndex = int.TryParse(saved.GetValueOrDefault("role", "0"), out var rl) && rl is >= 0 and <= 2 ? rl : 0;
        cbMode.SelectedIndex = int.TryParse(saved.GetValueOrDefault("mode", "1"), out var md) && md is >= 0 and <= 2 ? md : 1;
        tbToken.Text = saved.GetValueOrDefault("token", "");
        chkVlm.Checked = saved.GetValueOrDefault("vlm", "0") == "1";
        cbVlm.Text = saved.GetValueOrDefault("vlmModel", Vlm.DefaultModel);
        chkDate.Checked = saved.GetValueOrDefault("useDate", "") == "1";
        dtp.Value = DateTime.TryParseExact(saved.GetValueOrDefault("date", ""), "yyyy-MM-dd",
                        System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out var d)
                    ? d : DateTime.Today.AddDays(-7);
        LoadParserSettings();
    }

    void SaveSettings()
    {
        saved["tpl"] = tbTpl.Text.Trim();
        saved["in"] = commonDir;
        saved["chainFolders"] = JsonSerializer.Serialize(chainFolders);
        saved["folderMode"] = cbFolders.SelectedIndex.ToString();
        saved["out"] = tbOut.Text.Trim();
        saved["autoUpdate"] = chkAutoUpd.Checked ? "1" : "0";
        saved["review"] = chkReview.Checked ? "1" : "0";
        saved["todo"] = chkTodo.Checked ? "1" : "0";
        saved["pics"] = chkPics.Checked ? "1" : "0";
        saved["server"] = tbServer.Text.Trim();
        saved["chkIn"] = tbChkIn.Text.Trim();
        saved["chkOut"] = tbChkOut.Text.Trim();
        saved["key"] = tbKey.Text.Trim();
        saved["role"] = cbRole.SelectedIndex.ToString();
        saved["mode"] = cbMode.SelectedIndex.ToString();
        saved["token"] = tbToken.Text.Trim();
        saved["vlm"] = chkVlm.Checked ? "1" : "0";
        saved["vlmModel"] = cbVlm.Text.Trim();
        saved["useDate"] = chkDate.Checked ? "1" : "0";
        saved["date"] = dtp.Value.ToString("yyyy-MM-dd");
        SaveParserSettings();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
            File.WriteAllText(SettingsPath, JsonSerializer.Serialize(saved));
        }
        catch { }
    }

    // ---------- сети из Лист2 ----------
    internal static XLWorkbook OpenShared(string path)
    {
        // Копируем в память: ClosedXML читает поток и после конструктора, закрывать его нельзя.
        using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var ms = new MemoryStream();
        fs.CopyTo(ms);
        ms.Position = 0;
        return new XLWorkbook(ms);
    }

    internal static List<Chain> ReadChains(XLWorkbook wb)
    {
        var ws2 = wb.Worksheets.FirstOrDefault(w => w.Name == "Лист2")
                  ?? throw new Exception("В файле нет листа «Лист2».");
        var res = new List<Chain>();
        var lay = DetectLayout(ws2);
        int lastCol = ws2.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 2;
        for (int c = lay.NameCol + 1; c <= lastCol; c++)
        {
            if (c == lay.BarcodeCol) continue;
            var name = ws2.Cell(1, c).GetString().Trim();
            if (name.Length > 0 && !IsCodeHeader(name) && !IsMetaHeader(name)) res.Add(new Chain(name, c));
        }
        return res;
    }

    // Раскладка Лист2: где штрихкоды и где наименования.
    // Сейчас: A — ШК, B — наименование, дальше сети. Старые шаблоны (A — наименование) тоже понимаются:
    // столбец A считается штрихкодами, если так подписан или в нём в основном длинные числа.
    internal record SheetLayout(int NameCol, int BarcodeCol);

    internal static SheetLayout DetectLayout(IXLWorksheet ws2)
    {
        if (IsCodeHeader(ws2.Cell(1, 1).GetString())) return new(2, 1);
        int last = Math.Min(ws2.LastRowUsed()?.RowNumber() ?? 1, 400), digits = 0, words = 0;
        for (int r = 2; r <= last; r++)
        {
            var v = Regex.Replace(ws2.Cell(r, 1).GetString(), @"[\s,;]+", "");
            if (v.Length == 0) continue;
            if (Regex.IsMatch(v, @"^\d{6,14}$")) digits++;
            else if (Regex.Matches(v, @"[А-Яа-яЁёA-Za-z]").Count >= 3) words++;
        }
        return digits >= words && digits > 0 ? new(2, 1) : new(1, 0);
    }

    // Служебные заголовки, которые не являются сетями.
    static bool IsMetaHeader(string h)
    {
        var l = h.ToLowerInvariant();
        return l.Contains("наимен") || l.Contains("назван") || l.Contains("товар") || l.Contains("категор")
               || l.Contains("групп") || l.Contains("раздел");
    }

    static bool IsCodeHeader(string h)
    {
        var l = h.ToLowerInvariant();
        return l.Contains("штрих") || l.Contains("ean") || l.Contains("артикул") || l.Contains("barcode")
               || Regex.IsMatch(l, @"(^|\s)код") || Regex.IsMatch(l, @"(^|[\s(])шк($|[\s).:,])");
    }

    // Список товаров Лист2 и (если есть колонка «Код»/«Штрихкод»/«EAN») индекс код -> строка.
    internal static (List<(int Row, string Name)> List, Dictionary<string, int>? Codes, int CodeCol) ReadList(XLWorkbook wb)
    {
        var ws2 = wb.Worksheets.FirstOrDefault(w => w.Name == "Лист2")
                  ?? throw new Exception("В файле нет листа «Лист2».");
        int last = ws2.LastRowUsed()?.RowNumber() ?? 1;
        var lay = DetectLayout(ws2);
        var list = new List<(int Row, string Name)>();
        for (int r = 2; r <= last; r++)
        {
            var n = ws2.Cell(r, lay.NameCol).GetString();
            if (!string.IsNullOrWhiteSpace(n)) list.Add((r, n));
        }
        int lastCol = ws2.Row(1).LastCellUsed()?.Address.ColumnNumber ?? 1;
        Dictionary<string, int>? codes = null;
        // столбец штрихкодов (A) — главный: туда же дописываются новые ШК; плюс любые столбцы с заголовком «Код/ШК/EAN…»
        int codeCol = lay.BarcodeCol;
        var codeCols = Enumerable.Range(1, Math.Max(lastCol, lay.BarcodeCol))
            .Where(c => c != lay.NameCol && (c == lay.BarcodeCol || IsCodeHeader(ws2.Cell(1, c).GetString())));
        foreach (int c in codeCols)
        {
            if (codeCol == 0) codeCol = c;
            codes ??= new Dictionary<string, int>();
            foreach (var (row, _) in list)
                foreach (var code in Regex.Split(ws2.Cell(row, c).GetString(), @"[^\d]+").Where(x => x.Length >= 4))
                    codes.TryAdd(code, row);
        }
        return (list, codes, codeCol);
    }

    // Цены, уже стоящие в Лист2 (в столбцах сетей) — для сравнения с другими сетями.
    internal static Dictionary<(int Col, int Row), double> ReadExisting(XLWorkbook wb, List<Chain> chains, List<(int Row, string Name)> list)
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
    internal static void CheckAnomalies(List<Item> items, Dictionary<(int Col, int Row), double> existing)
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
    internal static DateTime PhotoDate(string path)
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
    internal static void LogError(string file, Exception ex)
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
        bool perChain = cbFolders.SelectedIndex == 1;
        string dir = commonDir;
        if (!File.Exists(tpl)) { MessageBox.Show("Выберите файл хаммеры.xlsx."); return; }
        if (!perChain && !Directory.Exists(dir)) { MessageBox.Show("Выберите папку с фото."); return; }
        if (perChain && !chainFolders.Values.Any(Directory.Exists)) { MessageBox.Show("Выберите папки сетей (кнопка «Папки сетей…»)."); return; }
        if (string.IsNullOrWhiteSpace(tbOut.Text)) { MessageBox.Show("Укажите, куда сохранить результат."); return; }
        if (string.Equals(Path.GetFullPath(tpl), Path.GetFullPath(tbOut.Text.Trim()), StringComparison.OrdinalIgnoreCase))
        { MessageBox.Show("Сохраняйте результат в другой файл, чтобы не затереть исходный."); return; }
        SaveSettings();

        btnStart.Enabled = false;
        try
        {
            DateTime? from = chkDate.Checked ? dtp.Value.Date : null;
            lbl.Text = "Поиск фото…";
            var jobs = await Task.Run<(List<Photo> Photos, int Skipped)>(() =>
            {
                if (perChain) return Pipeline.FindPhotosByChain(chainFolders, from);
                var (fl, sk) = Pipeline.FindPhotos(dir, from);
                return (fl.Select(x => new Photo(x)).ToList(), sk);
            });
            if (jobs.Photos.Count == 0)
            {
                MessageBox.Show($"Нет фото для обработки (пропущено старых: {jobs.Skipped}).");
                lbl.Text = "Готов";
                return;
            }
            if (cbRole.SelectedIndex == 2) { await RunRemote(tpl, jobs.Photos, jobs.Skipped); return; }

            if (!Pipeline.Gate.Wait(0))
            {
                MessageBox.Show("Сейчас идёт обработка задания с другого компьютера. Подождите, пока оно закончится.");
                return;
            }
            try
            {
                // нейросеть: проверяем, что Ollama запущена и модель скачана; иначе — предложить продолжить без неё
                string? vlmModel = null;
                if (chkVlm.Checked)
                {
                    string model = string.IsNullOrWhiteSpace(cbVlm.Text) ? Vlm.DefaultModel : cbVlm.Text.Trim();
                    lbl.Text = "Загрузка нейросети…";
                    var problem = await Pipeline.PrepareVlm(model);
                    if (problem == null) vlmModel = model;
                    else if (MessageBox.Show($"Нейросеть недоступна.\n{problem}\n\nПродолжить без неё?", "Нейросеть",
                                             MessageBoxButtons.YesNo) != DialogResult.Yes)
                    { lbl.Text = "Готов"; return; }
                }

                int total = jobs.Photos.Count;
                pb.Maximum = total; pb.Value = 0; tiles.Set(0, total);
                var rec = await Pipeline.Recognize(jobs.Photos, (OcrMode)Math.Max(0, cbMode.SelectedIndex), vlmModel,
                    n => BeginInvoke(() => { pb.Value = n; tiles.Set(n, total); lbl.Text = $"{n} / {total}"; }));

                lbl.Text = "Сопоставление с Лист2…";
                bool todo = chkTodo.Checked, pics = chkPics.Checked;
                string outPath = tbOut.Text.Trim();
                using var prep = await Task.Run(() => Pipeline.Prepare(tpl, rec.All));
                var toReview = Pipeline.ReviewList(prep);
                if (chkReview.Checked && toReview.Count > 0)
                {
                    lbl.Text = $"Проверка: {toReview.Count} ценников";
                    using var f = new ReviewForm(toReview, prep.List.Select(x => x.Name).ToList());
                    if (f.ShowDialog(this) != DialogResult.OK) { lbl.Text = "Сохранение отменено"; return; }
                }
                lbl.Text = "Сохранение…";
                var summary = await Task.Run(() => Pipeline.Finish(prep, todo, pics, outPath));
                lbl.Text = $"Готово: фото {total}, пропущено старых: {jobs.Skipped}. {summary}{Pipeline.VlmInfo(vlmModel, rec)}";
            }
            finally { Pipeline.Gate.Release(); }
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

    internal static void WriteRaw(XLWorkbook wb, List<ChainRows> perChain)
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

    internal static List<Item> MatchAll(List<ChainRows> perChain, List<(int Row, string Name)> list, Dictionary<string, int>? codes)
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
    internal static bool NeedsReview(Item it) =>
        it.Chain.Col > 0 && it.Tag.Price != null && it.M.Status is not ("OK" or "Ассортимент")
        && (it.M.Source is not ("справочник" or "код") || it.Anomaly);

    internal static void ApplyDecisions(List<Item> items, List<(int Row, string Name)> list)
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

    internal static string WriteResults(XLWorkbook wb, List<Item> items, int codeCol, List<Chain>? todoChains, List<(int Row, string Name)> list)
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
