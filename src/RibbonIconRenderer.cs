using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Renders Option 1 ("Mail Out — Top-Left") at crisp high-DPI vector quality via GDI+
    /// and returns a native COM IPictureDisp (with full 32-bit alpha transparency) for
    /// Classic Outlook's Ribbon without requiring stdole.dll.
    /// </summary>
    internal static class RibbonIconRenderer
    {
        private const int PICTYPE_ICON = 3;
        private static readonly Guid IID_IDispatch = new Guid("00020400-0000-0000-C000-000000000046");

        [StructLayout(LayoutKind.Sequential)]
        private struct PICTDESC_ICON
        {
            public int cbSizeOfStruct;
            public int picType;
            public IntPtr hicon;
            public int unused1;
            public int unused2;
        }

        [DllImport("oleaut32.dll", PreserveSig = false)]
        private static extern void OleCreatePictureIndirect(
            ref PICTDESC_ICON pictDesc,
            ref Guid riid,
            [MarshalAs(UnmanagedType.Bool)] bool fOwn,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObj);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        /// <summary>
        /// Creates a COM IPictureDisp for the Drag-N-Go ribbon button.
        /// </summary>
        public static object CreateRibbonPictureDisp(bool isActive)
        {
            using (Bitmap bmp = RenderMailOutTopLeftBitmap(64, isActive))
            {
                return BitmapToPictureDisp(bmp);
            }
        }

        /// <summary>
        /// Creates a COM IPictureDisp for the icon-only Settings gear button.
        /// </summary>
        public static object CreateSettingsGearPictureDisp()
        {
            using (Bitmap bmp = RenderSettingsGearBitmap(32))
            {
                return BitmapToPictureDisp(bmp);
            }
        }

        private static object BitmapToPictureDisp(Bitmap bmp)
        {
            IntPtr hIcon = bmp.GetHicon();
            try
            {
                PICTDESC_ICON desc = new PICTDESC_ICON();
                desc.cbSizeOfStruct = Marshal.SizeOf(typeof(PICTDESC_ICON));
                desc.picType = PICTYPE_ICON;
                desc.hicon = hIcon;

                Guid riid = IID_IDispatch;
                object picture;
                // fOwn = true transfers HICON ownership to COM IPictureDisp so it is freed cleanly
                OleCreatePictureIndirect(ref desc, ref riid, true, out picture);
                return picture;
            }
            catch
            {
                DestroyIcon(hIcon);
                throw;
            }
        }

        /// <summary>
        /// Renders a crisp minimal Fluent-style Settings gear icon (8 teeth + clean center hole).
        /// </summary>
        public static Bitmap RenderSettingsGearBitmap(int sizePx)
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

                Color gearColor = Color.FromArgb(255, 72, 70, 68); // Clean Fluent neutral slate (#484644)

                // Draw 8 rounded gear teeth radiating from center (16, 16)
                using (Pen toothPen = new Pen(gearColor, 4.2f))
                {
                    toothPen.StartCap = LineCap.Round;
                    toothPen.EndCap = LineCap.Round;
                    for (int i = 0; i < 8; i++)
                    {
                        double angle = i * Math.PI / 4.0;
                        float x1 = 16.0f + (float)(Math.Cos(angle) * 8.2);
                        float y1 = 16.0f + (float)(Math.Sin(angle) * 8.2);
                        float x2 = 16.0f + (float)(Math.Cos(angle) * 11.4);
                        float y2 = 16.0f + (float)(Math.Sin(angle) * 11.4);
                        g.DrawLine(toothPen, x1, y1, x2, y2);
                    }
                }

                // Draw main gear ring with transparent center cutout
                using (Pen ringPen = new Pen(gearColor, 4.2f))
                {
                    g.DrawEllipse(ringPen, 9.2f, 9.2f, 13.6f, 13.6f);
                }

                // Subtle inner center punch (ensures crisp ring hole)
                g.CompositingMode = CompositingMode.SourceCopy;
                using (SolidBrush clearBrush = new SolidBrush(Color.Transparent))
                {
                    g.FillEllipse(clearBrush, 11.6f, 11.6f, 8.8f, 8.8f);
                }
            }

            return bmp;
        }

        /// <summary>
        /// Renders the Option 1 ("Mail Out — Top-Left") icon in a 32x32 coordinate space scaled to sizePx.
        /// </summary>
        public static Bitmap RenderMailOutTopLeftBitmap(int sizePx, bool isActive)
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

                Color brandBlue = isActive
                    ? Color.FromArgb(255, 0, 120, 212)   // #0078D4 Outlook Blue
                    : Color.FromArgb(165, 96, 94, 92);   // Muted grey when paused
                Color envFill = isActive
                    ? Color.FromArgb(255, 232, 243, 252) // #E8F3FC soft blue fill
                    : Color.FromArgb(180, 243, 242, 241);
                Color statusDotColor = isActive
                    ? Color.FromArgb(255, 16, 124, 16)   // #107C10 Fluent Green
                    : Color.FromArgb(255, 161, 159, 157); // #A19F9D Neutral Grey
                Color white = Color.White;

                // 1. Envelope base (bottom-right balanced: x=9, y=9.5, w=20, h=15, rx=2.5)
                using (GraphicsPath envPath = CreateRoundedRectPath(9f, 9.5f, 20f, 15f, 2.5f))
                using (SolidBrush fillBrush = new SolidBrush(envFill))
                using (Pen borderPen = new Pen(brandBlue, 2.0f))
                {
                    borderPen.LineJoin = LineJoin.Round;
                    g.FillPath(fillBrush, envPath);
                    g.DrawPath(borderPen, envPath);
                }

                // 2. Envelope flap chevron: (12.5, 12.2) -> (19, 17.4) -> (27.8, 10.8)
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

                // 3. Top-left circular outbound badge (cx=8.5, cy=9.5, r=6.2) with white halo stroke
                float bx = 8.5f;
                float by = 9.5f;
                float br = 6.2f;
                using (SolidBrush badgeBrush = new SolidBrush(brandBlue))
                using (Pen badgeHalo = new Pen(white, 1.6f))
                {
                    g.FillEllipse(badgeBrush, bx - br, by - br, br * 2f, br * 2f);
                    g.DrawEllipse(badgeHalo, bx - br, by - br, br * 2f, br * 2f);
                }

                // 4. Crisp white top-left arrow inside badge: (11,12)->(6,7) + head (9.8,7)-(6,7)-(6,10.8)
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

                // 5. Status indicator dot (bottom-right: cx=26.5, cy=24.5, r=3.4)
                float dx = 26.5f;
                float dy = 24.5f;
                float dr = 3.4f;
                using (SolidBrush dotBrush = new SolidBrush(statusDotColor))
                using (Pen dotHalo = new Pen(white, 1.5f))
                {
                    g.FillEllipse(dotBrush, dx - dr, dy - dr, dr * 2f, dr * 2f);
                    g.DrawEllipse(dotHalo, dx - dr, dy - dr, dr * 2f, dr * 2f);
                }
            }

            return bmp;
        }

        private static GraphicsPath CreateRoundedRectPath(float x, float y, float width, float height, float radius)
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
