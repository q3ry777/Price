using System.Text.RegularExpressions;

// Ценник после сопоставления + решение пользователя из окна проверки.
sealed class Item
{
    public Chain Chain = null!;
    public Row Tag = null!;
    public MatchResult M = null!;
    public string? UserChoice;        // товар Лист2; "" — не записывать; null — решения нет (оставить автомат)
    public decimal? UserPrice;
    public bool Remember = true;
    public bool Anomaly;              // цена в разы отличается от прошлой или от других сетей

    public decimal? Price => UserPrice ?? Tag.Price;

    public string Line()
    {
        string mark = UserChoice == null ? "?" : UserChoice.Length == 0 ? "✖" : "✔";
        string name = string.IsNullOrWhiteSpace(Tag.Name) ? "(название не прочитано)" : Tag.Name;
        string now = UserChoice == null
            ? (M.Status == "Не найдено" ? "не найдено" : $"авто: {Matcher.Clean(M.ListName)}")
            : UserChoice.Length == 0 ? "не записывать" : UserChoice;
        return $"{mark}  {Chain.Name} | {Price:0.00} | {name}  →  {now}";
    }
}

// Окно проверки сомнительных ценников: фото, распознанное, цена, выбор товара Лист2.
sealed class ReviewForm : Form
{
    readonly List<Item> items;
    readonly List<string> products;
    readonly ListBox lst = new() { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true };
    readonly PictureBox pic = new() { Dock = DockStyle.Fill, SizeMode = PictureBoxSizeMode.Zoom, BackColor = Color.Black };
    readonly Label lblInfo = new() { Dock = DockStyle.Fill, AutoEllipsis = true };
    readonly TextBox tbPrice = new() { Width = 110 };
    readonly TextBox tbSearch = new() { Dock = DockStyle.Fill, PlaceholderText = "Поиск товара в Лист2 (несколько слов через пробел)" };
    readonly ListBox lstProd = new() { Dock = DockStyle.Fill, IntegralHeight = false };
    readonly CheckBox chkRemember = new() { Text = "Запомнить для следующих раз", AutoSize = true, Checked = true };
    string? imgPath;
    Image? img;
    int cur = -1;

    public ReviewForm(List<Item> items, List<string> products)
    {
        this.items = items;
        this.products = products.Select(Matcher.Clean).Where(x => x.Length > 0).Distinct().OrderBy(x => x).ToList();
        Text = $"Проверка ценников: {items.Count}";
        Icon = AppIcon.Get();
        float k = DeviceDpi / 96f;
        int S(int v) => (int)Math.Round(v * k);
        var wa = Screen.PrimaryScreen!.WorkingArea;
        Size = new Size(Math.Min(S(1200), wa.Width - 20), Math.Min(S(760), wa.Height - 20));
        tbPrice.Width = S(110);
        StartPosition = FormStartPosition.CenterParent;
        KeyPreview = true;

        var btnApply = new Button { Text = "Записать выбранный товар (Enter)", AutoSize = true };
        var btnNo = new Button { Text = "Не записывать (Del)", AutoSize = true };
        var btnNext = new Button { Text = "Пропустить →", AutoSize = true };
        var btnSave = new Button { Text = "Сохранить результат", AutoSize = true, DialogResult = DialogResult.OK };
        var btnCancel = new Button { Text = "Отменить сохранение", AutoSize = true, DialogResult = DialogResult.Cancel };

        var priceRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        priceRow.Controls.Add(new Label { Text = "Цена:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) });
        priceRow.Controls.Add(tbPrice);
        priceRow.Controls.Add(chkRemember);
        var actRow = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
        actRow.Controls.AddRange(new Control[] { btnApply, btnNo, btnNext });

        var right = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6 };
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 45));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, S(64)));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, S(34)));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, S(30)));
        right.RowStyles.Add(new RowStyle(SizeType.Percent, 55));
        right.RowStyles.Add(new RowStyle(SizeType.Absolute, S(40)));
        right.Controls.Add(pic, 0, 0);
        right.Controls.Add(lblInfo, 0, 1);
        right.Controls.Add(priceRow, 0, 2);
        right.Controls.Add(tbSearch, 0, 3);
        right.Controls.Add(lstProd, 0, 4);
        right.Controls.Add(actRow, 0, 5);

        var split = new SplitContainer { Dock = DockStyle.Fill };
        split.Panel1.Controls.Add(lst);
        split.Panel2.Controls.Add(right);

        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = S(48), FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(6) };
        bottom.Controls.Add(btnSave);
        bottom.Controls.Add(btnCancel);
        bottom.Controls.Add(new Label
        {
            AutoSize = true, Margin = new Padding(0, 8, 20, 0),
            Text = "Без решения («?») остаётся автоматический выбор: жёлтые — записываются, «не найдено» — нет."
        });
        Controls.Add(split);
        Controls.Add(bottom);
        AcceptButton = null;
        CancelButton = btnCancel;

        foreach (var it in items) lst.Items.Add(it.Line());
        lst.SelectedIndexChanged += (_, _) => ShowItem(lst.SelectedIndex);
        tbSearch.TextChanged += (_, _) => FillProducts();
        lstProd.DoubleClick += (_, _) => Apply();
        btnApply.Click += (_, _) => Apply();
        btnNo.Click += (_, _) => Decide("");
        btnNext.Click += (_, _) => Next();
        KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter && !e.Shift) { Apply(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Delete && ActiveControl != tbSearch && ActiveControl != tbPrice) { Decide(""); e.Handled = true; }
        };
        Shown += (_, _) =>
        {
            // ширину разделителя можно задать только когда окно уже получило размер
            try { split.SplitterDistance = Math.Min(S(470), Math.Max(S(200), split.Width / 2 - S(100))); } catch { }
            if (items.Count > 0) lst.SelectedIndex = 0;
        };
        FormClosed += (_, _) => img?.Dispose();
    }

    void ShowItem(int i)
    {
        if (i < 0 || i >= items.Count) return;
        cur = i;
        var it = items[i];
        var old = pic.Image;
        pic.Image = Crop(it.Tag);
        old?.Dispose();
        string name = string.IsNullOrWhiteSpace(it.Tag.Name) ? "(не прочитано)" : it.Tag.Name;
        string auto = it.M.Status == "Не найдено" || it.M.ListRow == 0 ? it.M.Reason
            : $"{it.M.Status}: {Matcher.Clean(it.M.ListName)} ({Math.Round(it.M.Score * 100)}%)" + (it.M.Reason.Length > 0 ? " — " + it.M.Reason : "");
        lblInfo.Text = $"{it.Chain.Name} · {it.Tag.File}   код: {(string.IsNullOrEmpty(it.Tag.Code) ? "—" : it.Tag.Code)}\n" +
                       $"Распознано: {name}\nАвтомат: {auto}";
        tbPrice.Text = it.Price?.ToString("0.00") ?? "";
        chkRemember.Checked = it.Remember;
        tbSearch.Text = "";
        FillProducts();
        var want = it.UserChoice is { Length: > 0 } u ? u : Matcher.Clean(it.M.ListName);
        int idx = want.Length > 0 ? lstProd.Items.IndexOf(want) : -1;
        lstProd.SelectedIndex = idx >= 0 ? idx : (lstProd.Items.Count > 0 ? 0 : -1);
    }

    void FillProducts()
    {
        lstProd.BeginUpdate();
        lstProd.Items.Clear();
        var q = tbSearch.Text.Trim().ToUpperInvariant().Replace('Ё', 'Е');
        if (q.Length == 0 && cur >= 0)
        {
            var cands = (items[cur].M.Cands ?? new()).Where(products.Contains).ToList();
            foreach (var c in cands) lstProd.Items.Add(c);
            foreach (var p in products.Where(p => !cands.Contains(p))) lstProd.Items.Add(p);
        }
        else
        {
            var parts = q.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            foreach (var p in products.Where(p => parts.All(w => p.ToUpperInvariant().Replace('Ё', 'Е').Contains(w))))
                lstProd.Items.Add(p);
        }
        lstProd.EndUpdate();
        if (lstProd.Items.Count > 0 && lstProd.SelectedIndex < 0) lstProd.SelectedIndex = 0;
    }

    void Apply()
    {
        if (lstProd.SelectedItem is not string p) { MessageBox.Show("Выберите товар в списке."); return; }
        Decide(p);
    }

    void Decide(string choice)
    {
        if (cur < 0) return;
        var it = items[cur];
        var t = tbPrice.Text.Trim().Replace(',', '.').Replace(" ", "");
        if (t.Length > 0)
        {
            if (!decimal.TryParse(t, System.Globalization.NumberStyles.Number, System.Globalization.CultureInfo.InvariantCulture, out var pr))
            { MessageBox.Show("Цена введена неверно."); return; }
            if (pr != it.Tag.Price) it.UserPrice = pr;
        }
        else if (choice.Length > 0) { MessageBox.Show("Укажите цену."); return; }
        it.UserChoice = choice;
        it.Remember = chkRemember.Checked;
        lst.Items[cur] = it.Line();
        Next();
    }

    void Next()
    {
        if (items.Count == 0) return;
        int start = cur;
        for (int k = 1; k <= items.Count; k++)
        {
            int j = (start + k) % items.Count;
            if (items[j].UserChoice == null) { lst.SelectedIndex = j; return; }
        }
        if (start + 1 < items.Count) lst.SelectedIndex = start + 1;
    }

    Image? Crop(Row r)
    {
        try
        {
            if (r.FullPath == null || !File.Exists(r.FullPath)) return null;
            if (imgPath != r.FullPath)
            {
                img?.Dispose();
                using var ms = new MemoryStream(File.ReadAllBytes(r.FullPath));
                using var tmp = Image.FromStream(ms);
                img = new Bitmap(tmp);
                Qr.ApplyExifOrientation(img);
                imgPath = r.FullPath;
            }
            if (img == null) return null;
            if (r.Box == null) return new Bitmap(img);
            double w = r.Box.R - r.Box.L, h = r.Box.B - r.Box.T;
            int x0 = (int)Math.Max(0, r.Box.L - w * 0.25), y0 = (int)Math.Max(0, r.Box.T - h * 0.35);
            int x1 = (int)Math.Min(img.Width, r.Box.R + w * 0.25), y1 = (int)Math.Min(img.Height, r.Box.B + h * 0.35);
            if (x1 - x0 < 10 || y1 - y0 < 10) return new Bitmap(img);
            var bmp = new Bitmap(x1 - x0, y1 - y0);
            using var g = Graphics.FromImage(bmp);
            g.DrawImage(img, new Rectangle(0, 0, bmp.Width, bmp.Height), new Rectangle(x0, y0, x1 - x0, y1 - y0), GraphicsUnit.Pixel);
            return bmp;
        }
        catch { return null; }
    }
}
