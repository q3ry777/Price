// Окно «Папки сетей»: для каждой сети из Лист2 — своя папка с фото (пустая — сеть пропускается).
sealed class ChainFoldersForm : Form
{
    readonly Dictionary<string, TextBox> boxes = new();
    public Dictionary<string, string> Result = new();

    public ChainFoldersForm(List<string> chains, Dictionary<string, string> current)
    {
        Text = "Папки с фото по сетям";
        Icon = AppIcon.Get();
        StartPosition = FormStartPosition.CenterParent;
        Size = new Size(820, Math.Min(700, 150 + chains.Count * 36));
        MinimizeBox = MaximizeBox = false;

        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, Padding = new Padding(10), AutoScroll = true };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 180));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 40));
        int r = 0;
        foreach (var c in chains)
        {
            t.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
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

        var ok = new Button { Text = "Готово", DialogResult = DialogResult.OK, Width = 110 };
        var cancel = new Button { Text = "Отмена", DialogResult = DialogResult.Cancel, Width = 110 };
        var bottom = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, Height = 44, Padding = new Padding(8) };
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
