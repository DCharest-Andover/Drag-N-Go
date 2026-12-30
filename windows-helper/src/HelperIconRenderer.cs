using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace DragNGoHelper
{
    /// <summary>
    /// Renders Option 1 ("Mail Out — Top-Left" with green active dot) for the tray icon and Floating Drag Pill.
    /// </summary>
    internal static class HelperIconRenderer
    {
        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        public static Icon CreateTrayIcon(int sizePx)
        {
            using (Bitmap bmp = RenderLogoBitmap(sizePx))
            {
                IntPtr hIcon = bmp.GetHicon();
                try
                {
                    using (Icon temp = Icon.FromHandle(hIcon))
                    {
                        return (Icon)temp.Clone();
                    }
                }
                finally
                {
                    DestroyIcon(hIcon);
                }
            }
        }

        public static Bitmap RenderLogoBitmap(int sizePx)
        {
            Bitmap bmp = new Bitmap(sizePx, sizePx, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.CompositingQuality = CompositingQuality.HighQuality;

                float scale = sizePx / 32f;
                g.ScaleTransform(scale, scale);

                Color brandBlue = Color.FromArgb(255, 0, 120, 212);
                Color envFill = Color.FromArgb(255, 232, 243, 252);
                Color dotGreen = Color.FromArgb(255, 16, 124, 16);
                Color white = Color.White;

                using (GraphicsPath envPath = CreateRoundedRectPath(9f, 9.5f, 20f, 15f, 2.5f))
                using (SolidBrush fillBrush = new SolidBrush(envFill))
                using (Pen borderPen = new Pen(brandBlue, 2.0f))
                {
                    borderPen.LineJoin = LineJoin.Round;
                    g.FillPath(fillBrush, envPath);
                    g.DrawPath(borderPen, envPath);
                }

                using (Pen flapPen = new Pen(brandBlue, 2.0f))
                {
                    flapPen.StartCap = LineCap.Round;
                    flapPen.EndCap = LineCap.Round;
                    flapPen.LineJoin = LineJoin.Round;
                    g.DrawLines(flapPen, new PointF[]
                    {
                        new PointF(12.5f, 12.2f),
                        new PointF(19.0f, 17.4f),
                        new PointF(27.8f, 10.8f)
                    });
                }

                float bx = 8.5f, by = 9.5f, br = 6.2f;
                using (SolidBrush badgeBrush = new SolidBrush(brandBlue))
                using (Pen badgeHalo = new Pen(white, 1.6f))
                {
                    g.FillEllipse(badgeBrush, bx - br, by - br, br * 2f, br * 2f);
                    g.DrawEllipse(badgeHalo, bx - br, by - br, br * 2f, br * 2f);
                }

                using (Pen arrowPen = new Pen(white, 1.9f))
                {
                    arrowPen.StartCap = LineCap.Round;
                    arrowPen.EndCap = LineCap.Round;
                    arrowPen.LineJoin = LineJoin.Round;
                    g.DrawLine(arrowPen, 11.0f, 12.0f, 6.0f, 7.0f);
                    g.DrawLines(arrowPen, new PointF[]
                    {
                        new PointF(9.8f, 7.0f),
                        new PointF(6.0f, 7.0f),
                        new PointF(6.0f, 10.8f)
                    });
                }

                float dx = 26.5f, dy = 24.5f, dr = 3.4f;
                using (SolidBrush dotBrush = new SolidBrush(dotGreen))
                using (Pen dotHalo = new Pen(white, 1.5f))
                {
                    g.FillEllipse(dotBrush, dx - dr, dy - dr, dr * 2f, dr * 2f);
                    g.DrawEllipse(dotHalo, dx - dr, dy - dr, dr * 2f, dr * 2f);
                }
            }
            return bmp;
        }

        public static GraphicsPath CreateRoundedRectPath(float x, float y, float width, float height, float radius)
        {
            float d = radius * 2f;
            GraphicsPath path = new GraphicsPath();
            path.AddArc(x, y, d, d, 180, 90);
            path.AddArc(x + width - d, y, d, d, 270, 90);
            path.AddArc(x + width - d, y + height - d, d, d, 0, 90);
            path.AddArc(x, y + height - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
