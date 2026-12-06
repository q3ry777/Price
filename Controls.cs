using System.Drawing.Drawing2D;

// Элементы оформления: переключатель-сегмент, чипы-категории, плитки статистики.

sealed class SegItems
{
    readonly SegControl owner;
    public SegItems(SegControl o) { owner = o; }
    public void AddRange(object[] items) { foreach (var i in items) owner.Add(i.ToString() ?? ""); }
}

// Переключатель на 2–3 варианта (вместо выпадающего списка).
sealed class SegControl : Control
{
    readonly List<string> items = new();
    int sel;
    public event EventHandler? SelectedIndexChanged;
    public SegItems Items { get; }

    public SegControl()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand;
        Items = new SegItems(this);
    }

    protected override Size DefaultSize => new(300, 34);
    protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); Height = (int)(34 * DeviceDpi / 96f); }

    internal void Add(string s) { items.Add(s); Invalidate(); }

    public int SelectedIndex
    {
        get => sel;
        set { if (value == sel) return; sel = value; Invalidate(); SelectedIndexChanged?.Invoke(this, EventArgs.Empty); }
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        if (!Enabled || items.Count == 0) return;
        float k = DeviceDpi / 96f;
        int pad = (int)(3 * k), w = Math.Max(1, (Width - 2 * pad) / items.Count);
        int idx = Math.Clamp((e.X - pad) / w, 0, items.Count - 1);
        SelectedIndex = idx;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Parent?.BackColor ?? Color.White);
        float k = DeviceDpi / 96f;
        int pad = (int)(3 * k), n = Math.Max(1, items.Count);
        using (var p = Theme.Round(new Rectangle(0, 0, Width - 1, Height - 1), (int)(9 * k))) using (var b = new SolidBrush(Theme.Bg)) g.FillPath(b, p);
        int w = (Width - 2 * pad) / n;
        const TextFormatFlags fl = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
        for (int i = 0; i < items.Count; i++)
        {
            var r = new Rectangle(pad + i * w, pad, w, Height - 2 * pad - 1);
            if (i == sel)
            {
                using var p = Theme.Round(r, (int)(7 * k));
                using (var b = new SolidBrush(Color.White)) g.FillPath(b, p);
                using (var pen = new Pen(Theme.Border)) g.DrawPath(pen, p);
            }
            using var f = new Font(Font, i == sel ? FontStyle.Bold : FontStyle.Regular);
            TextRenderer.DrawText(g, items[i], f, r, !Enabled ? Color.Gray : i == sel ? Theme.Accent : Theme.Muted, fl);
        }
    }
}

sealed class ChipItem
{
    public string Id, Title;
    public string Suffix = "";
    public bool Checked = true, IsNew;
    public Rectangle Bounds;
    public ChipItem(string id, string title) { Id = id; Title = title; }
    public string Label => Title + Suffix;
}

// Категории «чипами»: клик включает/выключает. Высота подгоняется под ширину.
sealed class ChipList : Control
{
    public readonly List<ChipItem> Items = new();
    public event EventHandler? Changed;
    int lastW = -1;

    public ChipList()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.ResizeRedraw, true);
        Cursor = Cursors.Hand;
        BackColor = Color.White;
    }

    const TextFormatFlags Fl = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;

    public void SetAll(bool v) { foreach (var i in Items) i.Checked = v; Invalidate(); Changed?.Invoke(this, EventArgs.Empty); }
    public void Rebuild() { Relayout(); Invalidate(); }

    void Relayout()
    {
        float k = DeviceDpi / 96f;
        int px = (int)(11 * k), py = (int)(5 * k), gap = (int)(6 * k);
        int h = TextRenderer.MeasureText("Ay", Font).Height + 2 * py, x = 0, y = 0;
        foreach (var it in Items)
        {
            int w = TextRenderer.MeasureText(it.Label, Font, new Size(int.MaxValue, h), Fl).Width + 2 * px;
            if (x > 0 && x + w > Width) { x = 0; y += h + gap; }
            it.Bounds = new Rectangle(x, y, Math.Min(w, Math.Max(1, Width)), h);
            x += w + gap;
        }
        int total = Items.Count == 0 ? h : y + h;
        if (Height != total) Height = total;
    }

    protected override void OnSizeChanged(EventArgs e)
    {
        base.OnSizeChanged(e);
        if (Width != lastW) { lastW = Width; Relayout(); }
    }

    protected override void OnMouseClick(MouseEventArgs e)
    {
        base.OnMouseClick(e);
        if (!Enabled) return;
        var it = Items.FirstOrDefault(i => i.Bounds.Contains(e.Location));
        if (it == null) return;
        it.Checked = !it.Checked;
        Invalidate();
        Changed?.Invoke(this, EventArgs.Empty);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(BackColor);
        foreach (var it in Items)
        {
            Color bg = !it.Checked ? ColorTranslator.FromHtml("#F1F3F5") : it.IsNew ? ColorTranslator.FromHtml("#FEF3C7") : ColorTranslator.FromHtml("#E3F3EE");
            Color fg = !Enabled ? Color.Gray : !it.Checked ? Theme.Muted : it.IsNew ? ColorTranslator.FromHtml("#92400E") : ColorTranslator.FromHtml("#0B5F4E");
            using (var p = Theme.Round(it.Bounds, it.Bounds.Height / 2)) using (var b = new SolidBrush(bg)) g.FillPath(b, p);
            TextRenderer.DrawText(g, it.Label, Font, it.Bounds, fg, Fl);
        }
    }
}

// Три плитки с числами: обработано / всего / осталось.
sealed class StatTiles : Control
{
    int done, total;
    public StatTiles()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint | ControlStyles.ResizeRedraw, true);
    }

    protected override Size DefaultSize => new(420, 60);
    public void Set(int d, int t) { done = d; total = t; Invalidate(); }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Parent?.BackColor ?? Color.White);
        float k = DeviceDpi / 96f;
        int gap = (int)(10 * k), w = (Width - 2 * gap) / 3;
        string[] caps = { "обработано", "всего", "осталось" };
        int[] vals = { done, total, Math.Max(0, total - done) };
        using var big = new Font(Font.FontFamily, 15f, FontStyle.Bold);
        using var small = new Font(Font.FontFamily, 8.5f);
        for (int i = 0; i < 3; i++)
        {
            var r = new Rectangle(i * (w + gap), 0, w, Height - 1);
            using (var p = Theme.Round(r, (int)(8 * k))) using (var b = new SolidBrush(ColorTranslator.FromHtml("#F5F7F9"))) g.FillPath(b, p);
            TextRenderer.DrawText(g, vals[i].ToString(), big, new Rectangle(r.X + (int)(10 * k), r.Y + (int)(6 * k), r.Width, (int)(24 * k)), Theme.Ink, TextFormatFlags.NoPadding);
            TextRenderer.DrawText(g, caps[i], small, new Rectangle(r.X + (int)(10 * k), r.Y + (int)(32 * k), r.Width, (int)(18 * k)), Theme.Muted, TextFormatFlags.NoPadding);
        }
    }
}
