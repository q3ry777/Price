using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using OpenCvSharp;

// Миниатюра ценника в ячейку Excel вместо имени файла (вырезка по рамке ценника, без рамки — всё фото).
// Имя файла остаётся в примечании к ячейке.
static class Thumbs
{
    public static bool On = true;
    const int MaxW = 220, MaxH = 160;
    static readonly Dictionary<string, (byte[] Jpg, int W, int H)?> Cache = new();

    public static void Put(IXLWorksheet ws, int r, int c, Row tag)
    {
        var cell = ws.Cell(r, c);
        var th = On ? Get(tag) : null;
        if (th == null) { cell.Value = tag.File; return; }
        try
        {
            ws.AddPicture(new MemoryStream(th.Value.Jpg), XLPictureFormat.Jpeg).MoveTo(cell).WithSize(th.Value.W, th.Value.H);
            if (ws.Row(r).Height < th.Value.H * 0.75 + 6) ws.Row(r).Height = th.Value.H * 0.75 + 6;
            if (ws.Column(c).Width < 33) ws.Column(c).Width = 33;
            ws.Row(r).Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
            cell.CreateComment().AddText(tag.File);
        }
        catch { cell.Value = tag.File; }
    }

    static (byte[] Jpg, int W, int H)? Get(Row tag)
    {
        if (string.IsNullOrEmpty(tag.FullPath) || !File.Exists(tag.FullPath)) return null;
        var b = tag.Box;
        string key = tag.FullPath + "|" + (b == null ? "" : $"{b.L:0},{b.T:0},{b.R:0},{b.B:0}");
        lock (Cache)
        {
            if (Cache.TryGetValue(key, out var hit)) return hit;
            (byte[], int, int)? res = null;
            try
            {
                using var src = Cv2.ImDecode(File.ReadAllBytes(tag.FullPath), ImreadModes.Color);
                if (!src.Empty())
                {
                    var rect = new Rect(0, 0, src.Width, src.Height);
                    if (b != null)
                    {
                        double w = b.R - b.L, h = b.B - b.T;
                        int x0 = (int)Math.Max(0, b.L - w * 0.15), y0 = (int)Math.Max(0, b.T - h * 0.2);
                        int x1 = (int)Math.Min(src.Width, b.R + w * 0.15), y1 = (int)Math.Min(src.Height, b.B + h * 0.2);
                        if (x1 - x0 >= 20 && y1 - y0 >= 20) rect = new Rect(x0, y0, x1 - x0, y1 - y0);
                    }
                    using var roi = new Mat(src, rect);
                    double k = Math.Min(1.0, Math.Min((double)MaxW / roi.Width, (double)MaxH / roi.Height));
                    using var small = roi.Resize(new OpenCvSharp.Size(0, 0), k, k, InterpolationFlags.Area);
                    Cv2.ImEncode(".jpg", small, out var buf, new ImageEncodingParam(ImwriteFlags.JpegQuality, 80));
                    res = (buf, small.Width, small.Height);
                }
            }
            catch { }
            Cache[key] = res;
            return res;
        }
    }
}
