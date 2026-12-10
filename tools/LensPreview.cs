using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using ImageLens;

internal static class LensPreview
{
    private const int Size = 34;

    private static Bitmap RenderNew(int super, bool hover)
    {
        int big = Size * super;
        Bitmap hi = new Bitmap(big, big, PixelFormat.Format32bppArgb);
        using (Graphics g = Graphics.FromImage(hi))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.Transparent);
            g.ScaleTransform(super, super);
            MagnifierOverlay.DrawIcon(g, hover);
        }
        return hi;
    }

    /// <summary>旧版造型：30px 画布、TransparencyKey + 椭圆 Region 的那一版。</summary>
    private static Bitmap RenderOld(int super)
    {
        int big = Size * super;
        Bitmap hi = new Bitmap(big, big, PixelFormat.Format32bppArgb);
        using (Graphics g = Graphics.FromImage(hi))
        {
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.Transparent);
            g.ScaleTransform(super, super);
            g.TranslateTransform(2f, 2f);   // 旧画布 30px，居中放进 34px 便于对比

            Rectangle bounds = new Rectangle(1, 1, 27, 27);
            using (LinearGradientBrush brush = new LinearGradientBrush(
                bounds, Color.FromArgb(46, 110, 235), Color.FromArgb(26, 76, 185),
                LinearGradientMode.ForwardDiagonal))
            {
                g.FillEllipse(brush, bounds);
            }
            using (Pen border = new Pen(Color.FromArgb(230, 240, 255), 1.2f))
            {
                g.DrawEllipse(border, bounds);
            }
            using (Pen white = new Pen(Color.White, 2f))
            {
                g.DrawEllipse(white, 7, 7, 12, 12);
                g.DrawLine(white, 16, 17, 22, 23);
            }
            using (Pen highlight = new Pen(Color.FromArgb(190, 220, 255), 1f))
            {
                g.DrawArc(highlight, 9, 9, 8, 8, 190, 80);
            }
        }
        return hi;
    }

    private static Bitmap Downscale(Bitmap hi)
    {
        Bitmap one = new Bitmap(Size, Size, PixelFormat.Format32bppPArgb);
        using (Graphics g = Graphics.FromImage(one))
        {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.CompositingMode = CompositingMode.SourceCopy;
            g.DrawImage(hi, new Rectangle(0, 0, Size, Size), 0, 0, hi.Width, hi.Height, GraphicsUnit.Pixel);
        }
        return one;
    }

    private static void DrawOnLight(Graphics g, Bitmap icon, Rectangle dest, bool zoomIn)
    {
        g.InterpolationMode = zoomIn ? InterpolationMode.NearestNeighbor : InterpolationMode.HighQualityBicubic;
        g.PixelOffsetMode = zoomIn ? PixelOffsetMode.Half : PixelOffsetMode.HighQuality;
        g.DrawImage(icon, dest);
    }

    /// <summary>左：旧造型；右：新造型。均按真实 1x 像素渲染后放大，便于看清细节。</summary>
    private static void SaveCompare(string path, int zoom)
    {
        int cell = Size * zoom;
        int gap = 16;
        using (Bitmap oldHi = RenderOld(4))
        using (Bitmap newHi = RenderNew(4, false))
        using (Bitmap oldIcon = Downscale(oldHi))
        using (Bitmap newIcon = Downscale(newHi))
        using (Bitmap canvas = new Bitmap(cell * 2 + gap, cell, PixelFormat.Format32bppArgb))
        using (Graphics g = Graphics.FromImage(canvas))
        {
            g.Clear(Color.FromArgb(255, 248, 249, 251));
            DrawOnLight(g, oldIcon, new Rectangle(0, 0, cell, cell), true);
            DrawOnLight(g, newIcon, new Rectangle(cell + gap, 0, cell, cell), true);
            canvas.Save(path, ImageFormat.Png);
        }
    }

    /// <summary>直接裁入真实截图中的布局按钮，与新放大镜并排，检验风格是否一致。</summary>
    private static void SaveRealCompare(string srcPath, string destPath, int zoom)
    {
        using (Bitmap src = new Bitmap(srcPath))
        {
            // 截图里布局按钮实际位于 x[109..134] y[48..73]，取 26x26
            Rectangle btnRect = new Rectangle(107, 46, 30, 30);
            using (Bitmap btn = src.Clone(btnRect, PixelFormat.Format32bppArgb))
            using (Bitmap newHi = RenderNew(4, false))
            using (Bitmap newIcon = Downscale(newHi))
            {
                int cell = 30 * zoom;
                int gap = 20;
                using (Bitmap canvas = new Bitmap(cell * 2 + gap, cell, PixelFormat.Format32bppArgb))
                using (Graphics g = Graphics.FromImage(canvas))
                {
                    g.Clear(Color.White);
                    g.InterpolationMode = InterpolationMode.NearestNeighbor;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.DrawImage(btn, new Rectangle(0, 0, cell, cell));
                    DrawOnLight(g, newIcon, new Rectangle(cell + gap, 0, cell, cell), true);
                    canvas.Save(destPath, ImageFormat.Png);
                }
            }
        }
    }

    private static void SaveSingle(string path, bool old, bool hover, int scale)
    {
        int w = Size * scale;
        Bitmap src = old ? RenderOld(scale) : RenderNew(scale, hover);
        using (src)
        using (Bitmap canvas = new Bitmap(w, w, PixelFormat.Format32bppArgb))
        using (Graphics g = Graphics.FromImage(canvas))
        {
            g.Clear(Color.FromArgb(255, 248, 249, 251));
            g.DrawImage(src, 0, 0, w, w);
            canvas.Save(path, ImageFormat.Png);
        }
    }

    public static void Main(string[] args)
    {
        string dir = args.Length > 0 ? args[0] : System.IO.Path.GetTempPath();
        SaveCompare(System.IO.Path.Combine(dir, "lens_compare_old_new.png"), 8);

        // Optional second argument: a screenshot containing the real Office
        // layout button. No machine-specific path is baked into the source.
        if (args.Length > 1 && !string.IsNullOrEmpty(args[1])
            && System.IO.File.Exists(args[1]))
        {
            SaveRealCompare(args[1],
                System.IO.Path.Combine(dir, "lens_vs_officebtn.png"), 8);
        }

        SaveSingle(System.IO.Path.Combine(dir, "lens_new_6x.png"), false, false, 6);
        SaveSingle(System.IO.Path.Combine(dir, "lens_new_hover_6x.png"), false, true, 6);
        SaveSingle(System.IO.Path.Combine(dir, "lens_old_6x.png"), true, false, 6);
        Console.WriteLine("saved to " + dir);
    }
}
