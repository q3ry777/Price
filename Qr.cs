using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using ZXing;
using ZXing.Common;

// Квадрат найденного QR / DataMatrix в координатах исходного фото (с учётом поворота по EXIF).
// Найденный код: QR/DataMatrix (Linear = false) или штрихкод EAN (Linear = true, Text — цифры).
sealed record QrBox(double Left, double Top, double Right, double Bottom, string Text = "", bool Linear = false)
{
    public double Cx => (Left + Right) / 2;
    public double Cy => (Top + Bottom) / 2;
}

static class Qr
{
    const int MaxSide = 2400; // большие фото уменьшаем: быстрее и надёжнее для ZXing

    public static List<QrBox> Find(string path)
    {
        var res = new List<QrBox>();
        try
        {
            using var ms = new MemoryStream(File.ReadAllBytes(path));
            using var src = Image.FromStream(ms, false, false);
            ApplyExifOrientation(src);

            double k = Math.Min(2.0, (double)MaxSide / Math.Max(src.Width, src.Height)); // мелкий QR: увеличить
            int w = Math.Max(1, (int)(src.Width * k)), h = Math.Max(1, (int)(src.Height * k));
            using var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.InterpolationMode = InterpolationMode.HighQualityBilinear;
                g.DrawImage(src, 0, 0, w, h);
            }

            var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            var bytes = new byte[data.Stride * h];
            System.Runtime.InteropServices.Marshal.Copy(data.Scan0, bytes, 0, bytes.Length);
            int stride = data.Stride;
            bmp.UnlockBits(data);

            // stride может быть больше w*4 — переупакуем без хвостов строк
            var packed = new byte[w * h * 4];
            for (int y = 0; y < h; y++) Buffer.BlockCopy(bytes, y * stride, packed, y * w * 4, w * 4);

            var source = new RGBLuminanceSource(packed, w, h, RGBLuminanceSource.BitmapFormat.BGRA32);
            var reader = new BarcodeReaderGeneric
            {
                AutoRotate = true,
                Options = new DecodingOptions
                {
                    TryHarder = true,
                    PossibleFormats = new List<BarcodeFormat> { BarcodeFormat.QR_CODE, BarcodeFormat.DATA_MATRIX, BarcodeFormat.EAN_13, BarcodeFormat.EAN_8 }
                }
            };
            var found = reader.DecodeMultiple(source);
            if (found == null) return res;
            foreach (var r in found)
            {
                var pts = r.ResultPoints?.Where(p => p != null).ToList();
                if (pts == null || pts.Count == 0) continue;
                bool linear = r.BarcodeFormat is BarcodeFormat.EAN_13 or BarcodeFormat.EAN_8;
                res.Add(new QrBox(pts.Min(p => p.X) / k, pts.Min(p => p.Y) / k,
                                  pts.Max(p => p.X) / k, pts.Max(p => p.Y) / k, r.Text ?? "", linear));
            }
        }
        catch { }
        return res;
    }

    public static void ApplyExifOrientation(Image img)
    {
        const int Tag = 0x0112;
        if (!img.PropertyIdList.Contains(Tag)) return;
        var v = img.GetPropertyItem(Tag)?.Value;
        if (v == null || v.Length == 0) return;
        var t = v[0] switch
        {
            2 => RotateFlipType.RotateNoneFlipX,
            3 => RotateFlipType.Rotate180FlipNone,
            4 => RotateFlipType.Rotate180FlipX,
            5 => RotateFlipType.Rotate90FlipX,
            6 => RotateFlipType.Rotate90FlipNone,
            7 => RotateFlipType.Rotate270FlipX,
            8 => RotateFlipType.Rotate270FlipNone,
            _ => RotateFlipType.RotateNoneFlipNone
        };
        if (t != RotateFlipType.RotateNoneFlipNone) img.RotateFlip(t);
    }
}
