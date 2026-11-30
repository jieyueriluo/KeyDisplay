// 生成程序图标 app.ico（多尺寸，PNG 压缩格式）
// 编译：csc /target:exe /out:MakeIcon.exe MakeIcon.cs
// 运行：MakeIcon.exe <输出路径>

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

internal static class MakeIcon
{
    private static GraphicsPath RoundRect(RectangleF r, float radius)
    {
        GraphicsPath p = new GraphicsPath();
        float d = radius * 2f;
        if (d > r.Width) d = r.Width;
        if (d > r.Height) d = r.Height;
        if (d <= 0.5f) { p.AddRectangle(r); return p; }
        p.AddArc(r.Left, r.Top, d, d, 180f, 90f);
        p.AddArc(r.Right - d, r.Top, d, d, 270f, 90f);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
        p.AddArc(r.Left, r.Bottom - d, d, d, 90f, 90f);
        p.CloseFigure();
        return p;
    }

    private static byte[] RenderPng(int size)
    {
        using (Bitmap bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb))
        {
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                float pad = size * 0.04f;
                RectangleF r = new RectangleF(pad, pad, size - pad * 2f, size - pad * 2f);
                using (GraphicsPath p = RoundRect(r, size * 0.19f))
                {
                    using (LinearGradientBrush br = new LinearGradientBrush(
                        new PointF(0f, r.Top), new PointF(0f, r.Bottom),
                        Color.FromArgb(255, 112, 162, 255), Color.FromArgb(255, 36, 88, 205)))
                    {
                        g.FillPath(br, p);
                    }
                    using (Pen pen = new Pen(Color.FromArgb(110, 255, 255, 255), Math.Max(1f, size * 0.012f)))
                    {
                        g.DrawPath(pen, p);
                    }
                }

                // 面板上的键盘图形
                float cx = size / 2f;
                float cy = size / 2f;
                float pw = size * 0.60f;
                float ph = size * 0.38f;
                RectangleF plate = new RectangleF(cx - pw / 2f, cy - ph / 2f, pw, ph);
                using (GraphicsPath pp = RoundRect(plate, size * 0.065f))
                using (SolidBrush pb = new SolidBrush(Color.FromArgb(242, 255, 255, 255)))
                {
                    g.FillPath(pb, pp);
                }

                Color dot = Color.FromArgb(255, 40, 90, 202);
                float dw = pw * 0.14f;
                float dh = ph * 0.20f;
                float gap = pw * 0.085f;
                float x0 = plate.Left + pw * 0.09f;
                float y0 = plate.Top + ph * 0.17f;
                for (int i = 0; i < 4; i++)
                {
                    RectangleF d = new RectangleF(x0 + i * (dw + gap), y0, dw, dh);
                    using (GraphicsPath dp = RoundRect(d, size * 0.022f))
                    using (SolidBrush db = new SolidBrush(dot))
                    {
                        g.FillPath(db, dp);
                    }
                }

                RectangleF bar = new RectangleF(plate.Left + pw * 0.28f, plate.Top + ph * 0.61f,
                    pw * 0.44f, dh);
                using (GraphicsPath bp = RoundRect(bar, size * 0.022f))
                using (SolidBrush bb = new SolidBrush(dot))
                {
                    g.FillPath(bb, bp);
                }
            }

            using (MemoryStream ms = new MemoryStream())
            {
                bmp.Save(ms, ImageFormat.Png);
                return ms.ToArray();
            }
        }
    }

    private static void Main(string[] args)
    {
        string outPath = args.Length > 0 ? args[0] : "app.ico";
        int[] sizes = new int[] { 16, 20, 24, 32, 40, 48, 64, 128, 256 };

        List<byte[]> data = new List<byte[]>();
        for (int i = 0; i < sizes.Length; i++) data.Add(RenderPng(sizes[i]));

        using (FileStream fs = new FileStream(outPath, FileMode.Create))
        {
            fs.Write(BitConverter.GetBytes((ushort)0), 0, 2);
            fs.Write(BitConverter.GetBytes((ushort)1), 0, 2);
            fs.Write(BitConverter.GetBytes((ushort)sizes.Length), 0, 2);

            int offset = 6 + 16 * sizes.Length;
            for (int i = 0; i < sizes.Length; i++)
            {
                int s = sizes[i];
                byte wh = (byte)(s >= 256 ? 0 : s);
                fs.WriteByte(wh);
                fs.WriteByte(wh);
                fs.WriteByte(0);
                fs.WriteByte(0);
                fs.Write(BitConverter.GetBytes((ushort)1), 0, 2);
                fs.Write(BitConverter.GetBytes((ushort)32), 0, 2);
                fs.Write(BitConverter.GetBytes(data[i].Length), 0, 4);
                fs.Write(BitConverter.GetBytes(offset), 0, 4);
                offset += data[i].Length;
            }
            for (int i = 0; i < sizes.Length; i++)
            {
                fs.Write(data[i], 0, data[i].Length);
            }
        }
        Console.WriteLine("icon written: " + outPath);
    }
}
