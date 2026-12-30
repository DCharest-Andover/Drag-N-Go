using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace DragNGoHelper
{
    /// <summary>
    /// Converts staged HTML emails (via Edge headless vector Print-to-PDF), Word docs (desktop Word COM),
    /// Excel/CSV docs (desktop Excel COM), and images (WIC via ImageToPdfConverter) 100% locally on Windows.
    /// Every converter safely falls back to keeping the original file on any error or password-protected file.
    /// </summary>
    internal static class NativePdfConverter
    {
        private const int WdExportFormatPDF = 17;
        private const int WdAlertsNone = 0;
        private const int XlTypePDF = 0;
        private const int MsoAutomationSecurityForceDisable = 3;

        private static readonly HashSet<string> WordExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".doc", ".docx", ".rtf"
        };

        private static readonly HashSet<string> ExcelExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv"
        };

        private static readonly HashSet<string> ImageExts = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".heic", ".heif", ".jpg", ".jpeg", ".png", ".gif", ".tif", ".tiff", ".webp", ".bmp"
        };

        private static readonly object OfficeComLock = new object();

        public static bool IsWordExtension(string ext)
        {
            return !string.IsNullOrEmpty(ext) && WordExts.Contains(ext);
        }

        public static bool IsExcelExtension(string ext)
        {
            return !string.IsNullOrEmpty(ext) && ExcelExts.Contains(ext);
        }

        public static bool IsImageExtension(string ext)
        {
            return !string.IsNullOrEmpty(ext) && ImageExts.Contains(ext);
        }

        private static string FindEdgeExecutable()
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Microsoft\Edge\Application\msedge.exe")
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i]))
                {
                    return candidates[i];
                }
            }
            return null;
        }

        /// <summary>
        /// Renders a standalone HTML email document into a crisp, selectable vector PDF using
        /// Edge headless Print-to-PDF (falling back to desktop Word COM if Edge isn't installed).
        /// </summary>
        public static bool TryConvertHtmlToPdf(string htmlContent, string pdfPath)
        {
            string tempWorkDir = Path.Combine(Path.GetTempPath(), "Drag-N-Go", "_html_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            try
            {
                Directory.CreateDirectory(tempWorkDir);
                string htmlPath = Path.Combine(tempWorkDir, "email.html");
                File.WriteAllText(htmlPath, htmlContent ?? string.Empty, Encoding.UTF8);

                string edgeExe = FindEdgeExecutable();
                if (!string.IsNullOrEmpty(edgeExe))
                {
                    string profileDir = Path.Combine(tempWorkDir, "edge_prof");
                    Directory.CreateDirectory(profileDir);

                    string fileUri = new Uri(htmlPath).AbsoluteUri;
                    string args = string.Format(
                        "--headless=new --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --no-pdf-header-footer --user-data-dir=\"{0}\" --print-to-pdf=\"{1}\" \"{2}\"",
                        profileDir, pdfPath, fileUri);

                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = edgeExe;
                    psi.Arguments = args;
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    psi.RedirectStandardOutput = true;
                    psi.RedirectStandardError = true;

                    using (Process proc = Process.Start(psi))
                    {
                        if (proc != null)
                        {
                            if (!proc.WaitForExit(25000))
                            {
                                try { proc.Kill(); } catch { }
                            }
                        }
                    }

                    if (File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0)
                    {
                        return true;
                    }
                }

                // Fallback: desktop Word COM
                return TryConvertWordFileToPdf(htmlPath, pdfPath);
            }
            catch
            {
                return false;
            }
            finally
            {
                try
                {
                    if (Directory.Exists(tempWorkDir))
                    {
                        Directory.Delete(tempWorkDir, true);
                    }
                }
                catch { }
            }
        }

        public static bool TryConvertWordFileToPdf(string wordFilePath, string pdfPath)
        {
            lock (OfficeComLock)
            {
                dynamic word = null;
                dynamic doc = null;
                try
                {
                    Type wordType = Type.GetTypeFromProgID("Word.Application");
                    if (wordType == null) return false;

                    word = Activator.CreateInstance(wordType);
                    word.Visible = false;
                    word.DisplayAlerts = WdAlertsNone;
                    try { word.AutomationSecurity = MsoAutomationSecurityForceDisable; } catch { }

                    doc = word.Documents.Open(
                        wordFilePath,
                        false,
                        true,
                        false,
                        Type.Missing,
                        Type.Missing,
                        false,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        false);

                    doc.ExportAsFixedFormat(pdfPath, WdExportFormatPDF);
                    return File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0;
                }
                catch
                {
                    return false;
                }
                finally
                {
                    if (doc != null)
                    {
                        try { doc.Close(false); } catch { }
                        try { Marshal.FinalReleaseComObject(doc); } catch { }
                    }
                    if (word != null)
                    {
                        try { word.Quit(false); } catch { }
                        try { Marshal.FinalReleaseComObject(word); } catch { }
                    }
                }
            }
        }

        public static bool TryConvertExcelFileToPdf(string excelFilePath, string pdfPath)
        {
            lock (OfficeComLock)
            {
                dynamic excel = null;
                dynamic wb = null;
                try
                {
                    Type excelType = Type.GetTypeFromProgID("Excel.Application");
                    if (excelType == null) return false;

                    excel = Activator.CreateInstance(excelType);
                    excel.Visible = false;
                    excel.DisplayAlerts = false;
                    try { excel.ScreenUpdating = false; } catch { }
                    try { excel.AskToUpdateLinks = false; } catch { }
                    try { excel.AutomationSecurity = MsoAutomationSecurityForceDisable; } catch { }

                    wb = excel.Workbooks.Open(
                        excelFilePath,
                        0,
                        true,
                        Type.Missing,
                        Type.Missing,
                        Type.Missing,
                        true,
                        Type.Missing,
                        Type.Missing,
                        false,
                        false);

                    wb.ExportAsFixedFormat(XlTypePDF, pdfPath);
                    return File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0;
                }
                catch
                {
                    return false;
                }
                finally
                {
                    if (wb != null)
                    {
                        try { wb.Close(false); } catch { }
                        try { Marshal.FinalReleaseComObject(wb); } catch { }
                    }
                    if (excel != null)
                    {
                        try { excel.Quit(); } catch { }
                        try { Marshal.FinalReleaseComObject(excel); } catch { }
                    }
                }
            }
        }

        public static bool TryConvertImageFileToPdf(string imageFilePath, string pdfPath)
        {
            try
            {
                return OutlookBrowserDrag.ImageToPdfConverter.TryConvertImageToPdf(imageFilePath, pdfPath);
            }
            catch
            {
                return false;
            }
        }
    }
}
