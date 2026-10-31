// Окно «Папки сетей»: для каждой сети из Лист2 — своя папка с фото (пустая — сеть пропускается).
sealed class ChainFoldersForm : Form
{
    readonly Dictionary<string, TextBox> boxes = new();
    public Dictionary<string, string> Result = new();

    public ChainFoldersForm(List<string> chains, Dictionary<string, string> current)
    {
        Text = "Папки с фото по сетям";
        Icon = AppIcon.Get();
        float k = DeviceDpi / 96f;
        int S(int v) => (int)Math.Round(v * k);
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(S(820), Math.Min(Screen.PrimaryScreen!.WorkingArea.Height - S(40), S(150 + chains.Count * 40)));
        MinimizeBox = MaximizeBox = false;

        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, Padding = new Padding(10), AutoScroll = true };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(180)));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(90)));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(40)));
        int r = 0;
        foreach (var c in chains)
        {
            t.RowStyles.Add(new RowStyle(SizeType.Absolute, S(36)));
            var tb = new TextBox { Dock = DockStyle.Fill, PlaceholderText = "папка не выбрана — сеть пропускается",
                                   Text = current.GetValueOrDefault(c, "") };
            var pick = new Button { Text = "Папка…", Dock = DockStyle.Fill };
            var clear = new Button { Text = "✖", Dock = DockStyle.Fill };
            pick.Click += (_, _) =>
            {
                using var d = new FolderBrowserDialog { InitialDirectory = Directory.Exists(tb.Text) ? tb.Text : "" };
                if (d.ShowDialog(this) == DialogResult.OK) tb.Text = d.SelectedPath;
            };
            clear.Click += (_, _) => tb.Text = "";
            t.Controls.Add(new Label { Text = c, AutoSize = false, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 0, r);
            t.Controls.Add(tb, 1, r); t.Controls.Add(pick, 2, r); t.Controls.Add(clear, 3, r);
            boxes[c] = tb;
            r++;
        }

        var ok = new Button { Text = "Готово", DialogResult = DialogResult.OK, AutoSize = true, MinimumSize = new Size(S(110), 0) };
        var cancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, AutoSize = true, MinimumSize = new Size(S(110), 0) };
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = S(48), Padding = new Padding(S(8)) };
        bottom.Controls.Add(cancel); bottom.Controls.Add(ok);
        Controls.Add(t);
        Controls.Add(bottom);
        AcceptButton = ok; CancelButton = cancel;

        FormClosing += (_, e) =>
        {
            if (DialogResult != DialogResult.OK) return;
            var bad = boxes.Where(kv => kv.Value.Text.Trim().Length > 0 && !Directory.Exists(kv.Value.Text.Trim())).Select(kv => kv.Key).ToList();
            if (bad.Count > 0)
            {
                MessageBox.Show(this, "Папка не найдена: " + string.Join(", ", bad));
                e.Cancel = true;
                return;
            }
            Result = boxes.Where(kv => kv.Value.Text.Trim().Length > 0).ToDictionary(kv => kv.Key, kv => kv.Value.Text.Trim());
        };
    }
}
