using System.Drawing.Drawing2D;

// Оформление: светлая тема с зелёным акцентом (цвет цены). Карточки, плоские кнопки, тонкий прогресс, вкладки.
static class Theme
{
    static Color C(string h) => ColorTranslator.FromHtml(h);
    public static readonly Color Bg = C("#EEF1F4"), CardBg = Color.White, Line = C("#E1E5EA"), Border = C("#CBD2DA"),
        Ink = C("#1B2430"), Muted = C("#4B5563"), Accent = C("#0E7C66"), AccentDark = C("#0B5F4E"), Hover = C("#F3F6F8"), Off = C("#E5E7EB");

    public static GraphicsPath Round(Rectangle r, int rad)
    {
        int d = Math.Max(1, rad * 2);
        var p = new GraphicsPath();
        p.AddArc(r.X, r.Y, d, d, 180, 90);
        p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
        p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }

    // Рекурсивно красит форму и все вложенные элементы. Кнопки с Tag = "primary" — зелёные.
    public static void Apply(Control c)
    {
        switch (c)
        {
            case Form f: f.BackColor = Bg; f.ForeColor = Ink; break;
            case TabPage tp: tp.UseVisualStyleBackColor = false; tp.BackColor = Bg; break;
            case TabControl tc: StyleTabs(tc); break;
            case Button b: StyleButton(b); break;
            case TextBox tb when tb.Tag as string == "log": break;
            case TextBox tb: tb.BorderStyle = BorderStyle.FixedSingle; tb.BackColor = Color.White; tb.ForeColor = Ink; break;
            case ComboBox cb: cb.FlatStyle = FlatStyle.Flat; cb.BackColor = Color.White; cb.ForeColor = Ink; break;
            case CheckedListBox cl: cl.BorderStyle = BorderStyle.FixedSingle; cl.ForeColor = Ink; break;
            case CheckBox ck: ck.ForeColor = Ink; break;
        }
        foreach (Control ch in c.Controls) Apply(ch);
    }

    static void StyleButton(Button b)
    {
        bool primary = b.Tag as string == "primary";
        b.FlatStyle = FlatStyle.Flat;
        b.Cursor = Cursors.Hand;
        b.UseVisualStyleBackColor = false;
        b.FlatAppearance.BorderSize = 1;
        if (primary)
        {
            b.Font = new Font(b.Font, FontStyle.Bold);
            void Paint() { b.BackColor = b.Enabled ? Accent : Off; b.ForeColor = b.Enabled ? Color.White : Muted; b.FlatAppearance.BorderColor = b.Enabled ? Accent : Border; }
            Paint();
            b.EnabledChanged += (_, _) => Paint();
            b.FlatAppearance.MouseOverBackColor = AccentDark;
            b.FlatAppearance.MouseDownBackColor = AccentDark;
        }
        else if (b.Tag as string == "outline")
        {
            b.Font = new Font(b.Font, FontStyle.Bold);
            b.BackColor = Color.White; b.ForeColor = Accent;
            b.FlatAppearance.BorderColor = Accent;
            b.FlatAppearance.MouseOverBackColor = Hover;
        }
        else
        {
            b.BackColor = Color.White; b.ForeColor = Ink;
            b.FlatAppearance.BorderColor = Border;
            b.FlatAppearance.MouseOverBackColor = Hover;
        }
    }

    static void StyleTabs(TabControl tc)
    {
        float k = tc.DeviceDpi / 96f;
        tc.DrawMode = TabDrawMode.OwnerDrawFixed;
        tc.SizeMode = TabSizeMode.Fixed;
        tc.ItemSize = new Size((int)(190 * k), (int)(34 * k));
        tc.Padding = new Point((int)(12 * k), (int)(4 * k));
        tc.DrawItem += (_, e) =>
        {
            bool sel = e.Index == tc.SelectedIndex;
            using (var br = new SolidBrush(sel ? Bg : Color.White)) e.Graphics.FillRectangle(br, e.Bounds);
            using var f = new Font(tc.Font, sel ? FontStyle.Bold : FontStyle.Regular);
            TextRenderer.DrawText(e.Graphics, tc.TabPages[e.Index].Text, f, e.Bounds, sel ? Accent : Muted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            if (sel) using (var p = new Pen(Accent, 2)) e.Graphics.DrawLine(p, e.Bounds.Left + 8, e.Bounds.Bottom - 2, e.Bounds.Right - 8, e.Bounds.Bottom - 2);
        };
    }
}

// Карточка: белая скруглённая панель с заголовком капсом (вместо рамки GroupBox).
sealed class CardBox : GroupBox
{
    public CardBox()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true);
        BackColor = Color.White;
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Parent?.BackColor ?? Theme.Bg);
        int rad = (int)(10 * DeviceDpi / 96f);
        using var path = Theme.Round(new Rectangle(0, 0, Width - 1, Height - 1), rad);
        using (var fill = new SolidBrush(Theme.CardBg)) g.FillPath(fill, path);
        using (var pen = new Pen(Theme.Line)) g.DrawPath(pen, path);
        using var f = new Font(Font.FontFamily, 7.5f, FontStyle.Bold);
        TextRenderer.DrawText(g, Text.ToUpperInvariant(), f, new Point((int)(12 * DeviceDpi / 96f), (int)(6 * DeviceDpi / 96f)), Theme.Muted);
    }
}

// Тонкий прогресс с зелёной заливкой (стандартный ProgressBar цвет не меняет).
sealed class ThemedProgress : ProgressBar
{
    public ThemedProgress()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
    }

    public new int Value { get => base.Value; set { base.Value = value; Invalidate(); } }
    public new int Maximum { get => base.Maximum; set { base.Maximum = value; Invalidate(); } }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Parent?.BackColor ?? Theme.Bg);
        int h = Math.Max(4, (int)(8 * DeviceDpi / 96f));
        var track = new Rectangle(0, (Height - h) / 2, Math.Max(2, Width - 1), h);
        using (var p = Theme.Round(track, h / 2)) using (var b = new SolidBrush(Theme.Line)) g.FillPath(b, p);
        int range = base.Maximum - Minimum;
        int w = range > 0 ? (int)(track.Width * (double)(base.Value - Minimum) / range) : 0;
        if (w <= 0) return;
        var fill = new Rectangle(track.X, track.Y, Math.Max(h, w), h);
        using (var p = Theme.Round(fill, h / 2)) using (var b = new SolidBrush(Theme.Accent)) g.FillPath(b, p);
    }
}
