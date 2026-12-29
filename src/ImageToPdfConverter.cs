using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Converts attached images (including iPhone HEIC/HEIF, WebP, multi-page TIF/TIFF,
    /// GIF, PNG, JPG/JPEG, BMP) to clean PDFs locally using Windows' built-in WIC codecs
    /// (PresentationCore.dll) and a zero-dependency PDF 1.4 writer.
    /// Automatically corrects EXIF photo orientation and flattens transparent backgrounds onto white.
    /// </summary>
    internal static class ImageToPdfConverter
    {
        private const int MaxLongestEdgePx = 2400;
        private const int JpegQuality = 92;
        private const double LetterShortPt = 612.0;  // 8.5 in
        private const double LetterLongPt = 792.0;   // 11.0 in
        private const double MarginPt = 24.0;        // 1/3 in clean margin

        private sealed class EncodedPage
        {
            public int PixelWidth;
            public int PixelHeight;
            public byte[] JpegBytes;
        }

        public static bool IsConvertibleImageExtension(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return false;
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext == ".heic" ||
                   ext == ".heif" ||
                   ext == ".webp" ||
                   ext == ".jpg" ||
                   ext == ".jpeg" ||
                   ext == ".png" ||
                   ext == ".gif" ||
                   ext == ".tif" ||
                   ext == ".tiff" ||
                   ext == ".bmp";
        }

        /// <summary>
        /// Decodes an image file via Windows Imaging Component (WIC) and writes a PDF file.
        /// Multi-page TIFFs produce one PDF page per TIFF page; other formats produce one page.
        /// Returns false safely if the image is unreadable or a codec is unavailable.
        /// </summary>
        public static bool TryConvertImageToPdf(string inputImagePath, string outputPdfPath)
        {
            try
            {
                if (string.IsNullOrEmpty(inputImagePath) || !File.Exists(inputImagePath))
                {
                    return false;
                }

                List<EncodedPage> pages = new List<EncodedPage>();
                string ext = Path.GetExtension(inputImagePath).ToLowerInvariant();
                bool isMultiPageFormat = (ext == ".tif" || ext == ".tiff");

                using (FileStream fs = new FileStream(inputImagePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    BitmapDecoder decoder = BitmapDecoder.Create(
                        fs,
                        BitmapCreateOptions.PreservePixelFormat,
                        BitmapCacheOption.OnLoad);

                    if (decoder == null || decoder.Frames == null || decoder.Frames.Count == 0)
                    {
                        return false;
                    }

                    int frameLimit = isMultiPageFormat ? decoder.Frames.Count : 1;
                    for (int i = 0; i < frameLimit; i++)
                    {
                        BitmapFrame frame = decoder.Frames[i];
                        EncodedPage encoded = RenderFrameToJpeg(frame);
                        if (encoded != null && encoded.JpegBytes != null && encoded.JpegBytes.Length > 0)
                        {
                            pages.Add(encoded);
                        }
                    }
                }

                if (pages.Count == 0)
                {
                    return false;
                }

                WritePdfDocument(pages, outputPdfPath);
                return File.Exists(outputPdfPath) && new FileInfo(outputPdfPath).Length > 0;
            }
            catch
            {
                return false;
            }
        }

        private static EncodedPage RenderFrameToJpeg(BitmapFrame frame)
        {
            if (frame == null || frame.PixelWidth <= 0 || frame.PixelHeight <= 0)
            {
                return null;
            }

            // 1. Apply EXIF orientation (critical so vertical iPhone HEIC/JPG photos are upright!)
            BitmapSource oriented = ApplyExifOrientation(frame);

            int srcW = oriented.PixelWidth;
            int srcH = oriented.PixelHeight;
            if (srcW <= 0 || srcH <= 0) return null;

            // 2. Clamp ultra-high-res camera photos to 2400px longest edge for crisp, compact PDFs
            int dstW = srcW;
            int dstH = srcH;
            int longest = Math.Max(srcW, srcH);
            if (longest > MaxLongestEdgePx)
            {
                double scale = (double)MaxLongestEdgePx / (double)longest;
                dstW = Math.Max(1, (int)Math.Round(srcW * scale));
                dstH = Math.Max(1, (int)Math.Round(srcH * scale));
            }

            // 3. Flatten onto an opaque white background (prevents black backgrounds on transparent PNG/GIF/WebP)
            DrawingVisual visual = new DrawingVisual();
            using (DrawingContext dc = visual.RenderOpen())
            {
                dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, dstW, dstH));
                dc.DrawImage(oriented, new Rect(0, 0, dstW, dstH));
            }

            RenderTargetBitmap rtb = new RenderTargetBitmap(dstW, dstH, 96.0, 96.0, PixelFormats.Pbgra32);
            rtb.Render(visual);

            JpegBitmapEncoder encoder = new JpegBitmapEncoder();
            encoder.QualityLevel = JpegQuality;
            encoder.Frames.Add(BitmapFrame.Create(rtb));

            using (MemoryStream ms = new MemoryStream())
            {
                encoder.Save(ms);
                EncodedPage page = new EncodedPage();
                page.PixelWidth = dstW;
                page.PixelHeight = dstH;
                page.JpegBytes = ms.ToArray();
                return page;
            }
        }

        private static BitmapSource ApplyExifOrientation(BitmapFrame frame)
        {
            ushort orientation = ReadExifOrientation(frame);
            Transform transform = null;

            switch (orientation)
            {
                case 2: // Flip horizontal
                    transform = new ScaleTransform(-1, 1);
                    break;
                case 3: // Rotate 180
                    transform = new RotateTransform(180);
                    break;
                case 4: // Flip vertical
                    transform = new ScaleTransform(1, -1);
                    break;
                case 5: // Rotate 90 + flip horizontal
                    TransformGroup g5 = new TransformGroup();
                    g5.Children.Add(new RotateTransform(90));
                    g5.Children.Add(new ScaleTransform(-1, 1));
                    transform = g5;
                    break;
                case 6: // Rotate 90 CW (standard portrait iPhone photo)
                    transform = new RotateTransform(90);
                    break;
                case 7: // Rotate 270 + flip horizontal
                    TransformGroup g7 = new TransformGroup();
                    g7.Children.Add(new RotateTransform(270));
                    g7.Children.Add(new ScaleTransform(-1, 1));
                    transform = g7;
                    break;
                case 8: // Rotate 270 CW
                    transform = new RotateTransform(270);
                    break;
                default:
                    return frame;
            }

            TransformedBitmap tb = new TransformedBitmap();
            tb.BeginInit();
            tb.Source = frame;
            tb.Transform = transform;
            tb.EndInit();
            tb.Freeze();
            return tb;
        }

        private static ushort ReadExifOrientation(BitmapFrame frame)
        {
            try
            {
                BitmapMetadata meta = frame.Metadata as BitmapMetadata;
                if (meta == null) return 1;

                string[] queries = new string[]
                {
                    "System.Photo.Orientation",
                    "/app1/ifd/{ushort=274}",
                    "/ifd/{ushort=274}",
                    "/xmp/tiff:Orientation"
                };

                for (int i = 0; i < queries.Length; i++)
                {
                    try
                    {
                        if (meta.ContainsQuery(queries[i]))
                        {
                            object val = meta.GetQuery(queries[i]);
                            if (val != null)
                            {
                                ushort parsed = Convert.ToUInt16(val, CultureInfo.InvariantCulture);
                                if (parsed >= 1 && parsed <= 8) return parsed;
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return 1;
        }

        /// <summary>
        /// Writes a standard, spec-compliant PDF 1.4 file containing one auto-oriented
        /// US Letter page per JPEG image frame.
        /// </summary>
        private static void WritePdfDocument(List<EncodedPage> pages, string outputPdfPath)
        {
            int pageCount = pages.Count;
            // Objects:
            //   1: Catalog
            //   2: Pages
            //   For each page i (0..pageCount-1):
            //     imgObj  = 3 + i*3
            //     cntObj  = 4 + i*3
            //     pageObj = 5 + i*3
            int totalObjects = 2 + (pageCount * 3);
            long[] offsets = new long[totalObjects + 1];

            using (FileStream fs = new FileStream(outputPdfPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                // Header with binary marker comment (PDF spec 1.4)
                WriteAscii(fs, "%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");

                // Object 1: Catalog
                offsets[1] = fs.Position;
                WriteAscii(fs, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

                // Object 2: Pages dictionary
                StringBuilder kids = new StringBuilder();
                for (int i = 0; i < pageCount; i++)
                {
                    if (i > 0) kids.Append(' ');
                    kids.Append(5 + (i * 3));
                    kids.Append(" 0 R");
                }
                offsets[2] = fs.Position;
                WriteAscii(fs, string.Format(
                    CultureInfo.InvariantCulture,
                    "2 0 obj\n<< /Type /Pages /Kids [{0}] /Count {1} >>\nendobj\n",
                    kids.ToString(),
                    pageCount));

                // Per-page objects
                for (int i = 0; i < pageCount; i++)
                {
                    EncodedPage p = pages[i];
                    int imgObjId = 3 + (i * 3);
                    int cntObjId = 4 + (i * 3);
                    int pageObjId = 5 + (i * 3);

                    bool landscape = p.PixelWidth > p.PixelHeight;
                    double pageW = landscape ? LetterLongPt : LetterShortPt;
                    double pageH = landscape ? LetterShortPt : LetterLongPt;

                    double availW = pageW - (MarginPt * 2.0);
                    double availH = pageH - (MarginPt * 2.0);

                    double scale = Math.Min(availW / (double)p.PixelWidth, availH / (double)p.PixelHeight);
                    double drawW = p.PixelWidth * scale;
                    double drawH = p.PixelHeight * scale;
                    double drawX = (pageW - drawW) / 2.0;
                    double drawY = (pageH - drawH) / 2.0;

                    // Image XObject (DCTDecode raw JPEG)
                    offsets[imgObjId] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /XObject /Subtype /Image /Width {1} /Height {2} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {3} >>\nstream\n",
                        imgObjId,
                        p.PixelWidth,
                        p.PixelHeight,
                        p.JpegBytes.Length));
                    fs.Write(p.JpegBytes, 0, p.JpegBytes.Length);
                    WriteAscii(fs, "\nendstream\nendobj\n");

                    // Content stream placing the image centered on the page
                    string contentCmd = string.Format(
                        CultureInfo.InvariantCulture,
                        "q\n{0:0.###} 0 0 {1:0.###} {2:0.###} {3:0.###} cm\n/Im0 Do\nQ\n",
                        drawW,
                        drawH,
                        drawX,
                        drawY);
                    byte[] contentBytes = Encoding.ASCII.GetBytes(contentCmd);

                    offsets[cntObjId] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Length {1} >>\nstream\n",
                        cntObjId,
                        contentBytes.Length));
                    fs.Write(contentBytes, 0, contentBytes.Length);
                    WriteAscii(fs, "endstream\nendobj\n");

                    // Page object
                    offsets[pageObjId] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {1:0.###} {2:0.###}] /Resources << /XObject << /Im0 {3} 0 R >> >> /Contents {4} 0 R >>\nendobj\n",
                        pageObjId,
                        pageW,
                        pageH,
                        imgObjId,
                        cntObjId));
                }

                // Cross-reference table
                long xrefPos = fs.Position;
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "xref\n0 {0}\n", totalObjects + 1));
                WriteAscii(fs, "0000000000 65535 f \n");
                for (int id = 1; id <= totalObjects; id++)
                {
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "{0:0000000000} 00000 n \n", offsets[id]));
                }

                // Trailer
                WriteAscii(fs, string.Format(
                    CultureInfo.InvariantCulture,
                    "trailer\n<< /Size {0} /Root 1 0 R >>\nstartxref\n{1}\n%%EOF\n",
                    totalObjects + 1,
                    xrefPos));
            }
        }

        private static void WriteAscii(Stream stream, string text)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
