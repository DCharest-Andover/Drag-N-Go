using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Exports currently selected Classic Outlook emails (native Outlook/Word PDF + binary attachments,
    /// or .msg) or selected attachments into a private user %TEMP%\Drag-N-Go session folder.
    /// Optionally converts attached .msg emails recursively to PDF and extracts their inner attachments.
    /// Works across Main Inbox, Shared Mailboxes, Delegate folders, PSTs, and pop-out Inspectors.
    /// </summary>
    internal sealed class OutlookItemExporter : IDisposable
    {
        private const int OlMail = 43;
        private const int OlMSGUnicode = 3;
        private const int OlMHTML = 10;
        private const int OlByValue = 1;
        private const int OlEmbeddeditem = 5;
        private const int OlDiscard = 1;

        private const int WdExportFormatPDF = 17;
        private const int WdAlertsNone = 0;
        private const int XlTypePDF = 0;
        private const int MsoAutomationSecurityForceDisable = 3;

        private const string PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B";
        private const string PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F";

        private static readonly Regex InvalidPathCharsRegex = new Regex(@"[\\/:*?""<>|\x00-\x1F]", RegexOptions.Compiled);
        private static readonly Regex MultiSpaceRegex = new Regex(@"\s+", RegexOptions.Compiled);
        private static readonly Regex WindowsReservedRegex = new Regex(@"^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        private readonly object _outlookApp;
        private readonly AddinConfig _config;
        private readonly TempFileManager _tempManager;
        private object _wordApp;
        private object _excelApp;
        private bool _disposed;

        public OutlookItemExporter(object outlookApp, AddinConfig config, TempFileManager tempManager)
        {
            _outlookApp = outlookApp;
            _config = config;
            _tempManager = tempManager;
        }

        /// <summary>
        /// Quickly checks whether Outlook currently has a draggable email or attachment selected.
        /// Must be called on Outlook's STA UI thread.
        /// </summary>
        public bool HasDraggableSelection(string downChildClassName)
        {
            try
            {
                dynamic app = _outlookApp;
                dynamic activeWindow = app.ActiveWindow();
                if (activeWindow == null) return false;

                // Check attachment selection first
                if (IsAttachmentDragContext(activeWindow, downChildClassName))
                {
                    return true;
                }

                // Do not intercept text-selection drags inside the Reading Pane / email body editor
                if (IsBodyTextEditorClass(downChildClassName))
                {
                    return false;
                }

                // Check Explorer message selection
                if (IsExplorer(activeWindow))
                {
                    dynamic selection = activeWindow.Selection;
                    if (selection != null && (int)selection.Count > 0)
                    {
                        for (int i = 1; i <= (int)selection.Count; i++)
                        {
                            dynamic item = selection.Item(i);
                            if (item != null && GetItemClass(item) == OlMail)
                            {
                                return true;
                            }
                        }
                    }
                    return false;
                }

                // Check open Inspector email window
                if (IsInspector(activeWindow))
                {
                    dynamic currentItem = activeWindow.CurrentItem;
                    return currentItem != null && GetItemClass(currentItem) == OlMail;
                }
            }
            catch (Exception ex)
            {
                _tempManager.Log("HasDraggableSelection error: " + ex.Message);
            }

            return false;
        }

        /// <summary>
        /// Exports the currently dragged attachment(s) or email(s) to a fresh %TEMP%\Drag-N-Go session folder
        /// and returns the full local file paths ready for Windows CF_HDROP drag-and-drop.
        /// Must be called on Outlook's STA UI thread.
        /// </summary>
        public string[] ExportCurrentDragSelection(string downChildClassName)
        {
            List<string> exportedFiles = new List<string>();
            HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                dynamic app = _outlookApp;
                dynamic activeWindow = app.ActiveWindow();
                if (activeWindow == null) return new string[0];

                string sessionDir = _tempManager.CreateDragSessionFolder();

                // Case 1: User is dragging one or more selected attachments from the attachment well
                if (IsAttachmentDragContext(activeWindow, downChildClassName))
                {
                    dynamic attSelection = activeWindow.AttachmentSelection;
                    int count = (int)attSelection.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        dynamic att = attSelection.Item(i);
                        ProcessSingleAttachment(att, sessionDir, usedNames, exportedFiles, 0);
                    }
                    _tempManager.Log(string.Format("Exported {0} file(s) from dragged attachment(s) to {1}", exportedFiles.Count, sessionDir));
                    return exportedFiles.ToArray();
                }

                // Case 2: User is dragging email(s) from an Explorer (Main Inbox, Shared Mailbox, etc.)
                if (IsExplorer(activeWindow))
                {
                    dynamic selection = activeWindow.Selection;
                    if (selection != null)
                    {
                        int count = (int)selection.Count;
                        for (int i = 1; i <= count; i++)
                        {
                            dynamic item = selection.Item(i);
                            if (item != null && GetItemClass(item) == OlMail)
                            {
                                ExportMailItem(item, sessionDir, usedNames, exportedFiles, 0);
                            }
                        }
                    }
                }
                else if (IsInspector(activeWindow))
                {
                    dynamic currentItem = activeWindow.CurrentItem;
                    if (currentItem != null && GetItemClass(currentItem) == OlMail)
                    {
                        ExportMailItem(currentItem, sessionDir, usedNames, exportedFiles, 0);
                    }
                }

                _tempManager.Log(string.Format("Exported {0} file(s) from selected email(s) to {1}", exportedFiles.Count, sessionDir));
            }
            catch (Exception ex)
            {
                _tempManager.Log("ExportCurrentDragSelection error: " + ex.Message);
            }

            return exportedFiles.ToArray();
        }

        private void ExportMailItem(
            dynamic mailItem,
            string sessionDir,
            HashSet<string> usedNames,
            List<string> exportedFiles,
            int depth)
        {
            string rawSubject = string.Empty;
            try { rawSubject = (string)mailItem.Subject; } catch { }

            string baseName = SanitizePathSegment(rawSubject, "Untitled Email", 90);
            bool pdfSucceeded = false;

            // 1. Export email as native Outlook/Word PDF (preserves exact Outlook print formatting & images)
            if (_config.ExportEmailAsPdf)
            {
                string pdfFileName = DeduplicateFileName(baseName + ".pdf", usedNames);
                string pdfPath = Path.Combine(sessionDir, pdfFileName);
                pdfSucceeded = TryExportMailItemToPdf(mailItem, pdfPath);
                if (pdfSucceeded && File.Exists(pdfPath))
                {
                    exportedFiles.Add(pdfPath);
                }
                else
                {
                    usedNames.Remove(pdfFileName);
                }
            }

            // 2. Export .msg if configured OR as fallback if PDF export failed
            if (_config.ExportEmailAsMsg || (_config.ExportEmailAsPdf && !pdfSucceeded))
            {
                string msgFileName = DeduplicateFileName(baseName + ".msg", usedNames);
                string msgPath = Path.Combine(sessionDir, msgFileName);
                try
                {
                    mailItem.SaveAs(msgPath, OlMSGUnicode);
                    if (File.Exists(msgPath))
                    {
                        exportedFiles.Add(msgPath);
                    }
                }
                catch (Exception ex)
                {
                    _tempManager.Log("MailItem.SaveAs(.msg) failed: " + ex.Message);
                }
            }

            // 3. Extract all real non-inline file attachments (and convert attached .msg if enabled)
            if (_config.IncludeAttachments)
            {
                ExtractMailAttachments(mailItem, sessionDir, usedNames, exportedFiles, depth);
            }
        }

        private bool TryExportMailItemToPdf(dynamic mailItem, string pdfPath)
        {
            string tempMhtPath = Path.Combine(
                Path.GetDirectoryName(pdfPath),
                string.Format("_src_{0}.mht", Guid.NewGuid().ToString("N").Substring(0, 8)));

            dynamic doc = null;
            try
            {
                // Outlook's SaveAs(olMHTML) preserves From/Sent/To/Cc/Subject header + original HTML + embedded CID images
                mailItem.SaveAs(tempMhtPath, OlMHTML);
                if (!File.Exists(tempMhtPath))
                {
                    return false;
                }

                dynamic word = GetOrCreateWordApplication();
                if (word == null)
                {
                    return false;
                }

                doc = word.Documents.Open(
                    tempMhtPath,
                    false, // ConfirmConversions
                    true,  // ReadOnly
                    false, // AddToRecentFiles
                    Type.Missing,
                    Type.Missing,
                    false,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    false  // Visible
                );

                doc.ExportAsFixedFormat(pdfPath, WdExportFormatPDF);
                return File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Native Word PDF export failed (will reset Word & fallback if needed): " + ex.Message);
                ResetWordApplication();
                return false;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    try { Marshal.FinalReleaseComObject(doc); } catch { }
                }

                try
                {
                    if (File.Exists(tempMhtPath))
                    {
                        File.Delete(tempMhtPath);
                    }
                }
                catch { }
            }
        }

        private object GetOrCreateWordApplication()
        {
            if (_wordApp != null)
            {
                try
                {
                    dynamic existing = _wordApp;
                    string ver = existing.Version;
                    if (!string.IsNullOrEmpty(ver))
                    {
                        return _wordApp;
                    }
                }
                catch
                {
                    ResetWordApplication();
                }
            }

            try
            {
                Type wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null) return null;

                dynamic word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = WdAlertsNone;
                try { word.AutomationSecurity = MsoAutomationSecurityForceDisable; } catch { }
                _wordApp = word;
                return _wordApp;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Unable to start Word COM for PDF export: " + ex.Message);
                return null;
            }
        }

        private void ResetWordApplication()
        {
            if (_wordApp != null)
            {
                try
                {
                    dynamic word = _wordApp;
                    bool isVisible = false;
                    int docCount = 0;
                    try { isVisible = (bool)word.Visible; } catch { }
                    try { docCount = (int)word.Documents.Count; } catch { }

                    // Only quit Word if it is still our hidden background instance with no user documents open
                    if (!isVisible && docCount == 0)
                    {
                        word.Quit(false);
                    }
                }
                catch { }
                try { Marshal.FinalReleaseComObject(_wordApp); } catch { }
                _wordApp = null;
            }
        }

        private object GetOrCreateExcelApplication()
        {
            if (_excelApp != null)
            {
                try
                {
                    dynamic existing = _excelApp;
                    string ver = existing.Version;
                    if (!string.IsNullOrEmpty(ver))
                    {
                        return _excelApp;
                    }
                }
                catch
                {
                    ResetExcelApplication();
                }
            }

            try
            {
                Type excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType == null) return null;

                dynamic excel = Activator.CreateInstance(excelType);
                excel.Visible = false;
                excel.DisplayAlerts = false;
                try { excel.ScreenUpdating = false; } catch { }
                try { excel.AskToUpdateLinks = false; } catch { }
                try { excel.AutomationSecurity = MsoAutomationSecurityForceDisable; } catch { }
                _excelApp = excel;
                return _excelApp;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Unable to start Excel COM for PDF export: " + ex.Message);
                return null;
            }
        }

        private void ResetExcelApplication()
        {
            if (_excelApp != null)
            {
                try
                {
                    dynamic excel = _excelApp;
                    bool isVisible = false;
                    int wbCount = 0;
                    try { isVisible = (bool)excel.Visible; } catch { }
                    try { wbCount = (int)excel.Workbooks.Count; } catch { }

                    // Only quit Excel if it is still our hidden background instance with no user workbooks open
                    if (!isVisible && wbCount == 0)
                    {
                        excel.Quit();
                    }
                }
                catch { }
                try { Marshal.FinalReleaseComObject(_excelApp); } catch { }
                _excelApp = null;
            }
        }

        private bool TryConvertWordFileToPdf(string wordFilePath, string pdfPath)
        {
            dynamic doc = null;
            try
            {
                dynamic word = GetOrCreateWordApplication();
                if (word == null) return false;

                doc = word.Documents.Open(
                    wordFilePath,
                    false, // ConfirmConversions
                    true,  // ReadOnly
                    false, // AddToRecentFiles
                    Type.Missing,
                    Type.Missing,
                    false,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    false  // Visible
                );

                doc.ExportAsFixedFormat(pdfPath, WdExportFormatPDF);
                return File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Word attachment PDF conversion failed (keeping original file): " + ex.Message);
                ResetWordApplication();
                return false;
            }
            finally
            {
                if (doc != null)
                {
                    try { doc.Close(false); } catch { }
                    try { Marshal.FinalReleaseComObject(doc); } catch { }
                }
            }
        }

        private bool TryConvertExcelFileToPdf(string excelFilePath, string pdfPath)
        {
            dynamic wb = null;
            try
            {
                dynamic excel = GetOrCreateExcelApplication();
                if (excel == null) return false;

                // Workbooks.Open(Filename, UpdateLinks=0, ReadOnly=true, ..., IgnoreReadOnlyRecommended=true, ..., Notify=false)
                wb = excel.Workbooks.Open(
                    excelFilePath,
                    0,     // UpdateLinks: do not update external links
                    true,  // ReadOnly
                    Type.Missing,
                    Type.Missing,
                    Type.Missing,
                    true,  // IgnoreReadOnlyRecommended
                    Type.Missing,
                    Type.Missing,
                    false, // Editable
                    false  // Notify
                );

                wb.ExportAsFixedFormat(XlTypePDF, pdfPath);
                return File.Exists(pdfPath) && new FileInfo(pdfPath).Length > 0;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Excel attachment PDF conversion failed (keeping original file): " + ex.Message);
                ResetExcelApplication();
                return false;
            }
            finally
            {
                if (wb != null)
                {
                    try { wb.Close(false); } catch { }
                    try { Marshal.FinalReleaseComObject(wb); } catch { }
                }
            }
        }

        private void ExtractMailAttachments(
            dynamic mailItem,
            string sessionDir,
            HashSet<string> usedNames,
            List<string> exportedFiles,
            int depth)
        {
            try
            {
                dynamic attachments = mailItem.Attachments;
                if (attachments == null) return;

                int count = (int)attachments.Count;
                if (count <= 0) return;

                string htmlBodyLower = string.Empty;
                try
                {
                    string html = (string)mailItem.HTMLBody;
                    if (!string.IsNullOrEmpty(html))
                    {
                        htmlBodyLower = html.ToLowerInvariant();
                    }
                }
                catch { }

                for (int i = 1; i <= count; i++)
                {
                    dynamic att = null;
                    try
                    {
                        att = attachments.Item(i);
                        if (att == null) continue;

                        if (IsInlineOrHiddenSignatureAttachment(att, htmlBodyLower))
                        {
                            continue;
                        }

                        ProcessSingleAttachment(att, sessionDir, usedNames, exportedFiles, depth);
                    }
                    catch (Exception ex)
                    {
                        _tempManager.Log("Skipping unreadable attachment: " + ex.Message);
                    }
                }
            }
            catch (Exception ex)
            {
                _tempManager.Log("ExtractMailAttachments error: " + ex.Message);
            }
        }

        /// <summary>
        /// Saves a single attachment. If ConvertAttachedMsgToPdf is enabled and the attachment
        /// is an embedded Outlook message or .msg file, opens it silently via Session.OpenSharedItem,
        /// converts it to PDF, and recursively extracts all inner attachments.
        /// </summary>
        private void ProcessSingleAttachment(
            dynamic att,
            string sessionDir,
            HashSet<string> usedNames,
            List<string> exportedFiles,
            int depth)
        {
            try
            {
                int attType = (int)att.Type;
                if (attType != OlByValue && attType != OlEmbeddeditem)
                {
                    return;
                }

                string rawName = string.Empty;
                try { rawName = (string)att.FileName; } catch { }
                if (string.IsNullOrEmpty(rawName))
                {
                    try { rawName = (string)att.DisplayName; } catch { }
                }

                bool isMsgAttachment = (attType == OlEmbeddeditem) ||
                    rawName.EndsWith(".msg", StringComparison.OrdinalIgnoreCase);

                if (isMsgAttachment && _config.ConvertAttachedMsgToPdf && depth < _config.MaxAttachedMsgDepth)
                {
                    bool converted = TryConvertAttachedMsgAttachment(att, sessionDir, usedNames, exportedFiles, depth + 1);
                    if (converted)
                    {
                        return;
                    }
                    // If conversion failed (e.g., calendar invite, contact, or IRM-protected .msg),
                    // fall through cleanly and keep the original .msg file!
                }

                string safeName = SanitizeFileName(rawName, "Attachment.bin");
                if (attType == OlEmbeddeditem && !safeName.EndsWith(".msg", StringComparison.OrdinalIgnoreCase))
                {
                    safeName = safeName + ".msg";
                }

                // Optional PDF conversion for attached Word docs, Excel docs (incl. CSV), and Images (incl. iPhone HEIC/HEIF, WebP, multi-page TIF)
                bool wantWordPdf = _config.ConvertAttachedWordToPdf && IsWordExtension(safeName);
                bool wantExcelPdf = _config.ConvertAttachedExcelToPdf && IsExcelExtension(safeName);
                bool wantImagePdf = _config.ConvertAttachedImagesToPdf && ImageToPdfConverter.IsConvertibleImageExtension(safeName);

                if (wantWordPdf || wantExcelPdf || wantImagePdf)
                {
                    string stem = Path.GetFileNameWithoutExtension(safeName);
                    if (string.IsNullOrEmpty(stem)) stem = "Attachment";
                    string pdfFileName = DeduplicateFileName(stem + ".pdf", usedNames);
                    string pdfPath = Path.Combine(sessionDir, pdfFileName);
                    string tempExt = Path.GetExtension(safeName);
                    string tempSrcPath = Path.Combine(
                        sessionDir,
                        string.Format("_conv_{0}{1}", Guid.NewGuid().ToString("N").Substring(0, 8), tempExt));

                    bool converted = false;
                    try
                    {
                        att.SaveAsFile(tempSrcPath);
                        if (File.Exists(tempSrcPath) && new FileInfo(tempSrcPath).Length > 0)
                        {
                            if (wantWordPdf)
                            {
                                converted = TryConvertWordFileToPdf(tempSrcPath, pdfPath);
                            }
                            else if (wantExcelPdf)
                            {
                                converted = TryConvertExcelFileToPdf(tempSrcPath, pdfPath);
                            }
                            else if (wantImagePdf)
                            {
                                converted = ImageToPdfConverter.TryConvertImageToPdf(tempSrcPath, pdfPath);
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        _tempManager.Log("Attachment PDF conversion error (falling back to original file): " + ex.Message);
                        converted = false;
                    }
                    finally
                    {
                        try
                        {
                            if (File.Exists(tempSrcPath))
                            {
                                File.Delete(tempSrcPath);
                            }
                        }
                        catch { }
                    }

                    if (converted && File.Exists(pdfPath))
                    {
                        exportedFiles.Add(pdfPath);
                        return;
                    }

                    // Release reserved PDF name and fall back to saving the original attachment cleanly
                    usedNames.Remove(pdfFileName);
                }

                safeName = DeduplicateFileName(safeName, usedNames);
                string fullPath = Path.Combine(sessionDir, safeName);
                att.SaveAsFile(fullPath);

                if (File.Exists(fullPath) && new FileInfo(fullPath).Length > 0)
                {
                    exportedFiles.Add(fullPath);
                }
            }
            catch (Exception ex)
            {
                _tempManager.Log("ProcessSingleAttachment error: " + ex.Message);
            }
        }

        private bool TryConvertAttachedMsgAttachment(
            dynamic att,
            string sessionDir,
            HashSet<string> usedNames,
            List<string> exportedFiles,
            int nextDepth)
        {
            string tempMsgPath = Path.Combine(
                sessionDir,
                string.Format("_attmsg_{0}.msg", Guid.NewGuid().ToString("N").Substring(0, 8)));

            dynamic openedItem = null;
            try
            {
                att.SaveAsFile(tempMsgPath);
                if (!File.Exists(tempMsgPath) || new FileInfo(tempMsgPath).Length == 0)
                {
                    return false;
                }

                dynamic app = _outlookApp;
                dynamic session = app.Session;
                if (session == null) return false;

                openedItem = session.OpenSharedItem(tempMsgPath);
                if (openedItem == null) return false;

                // Only convert MailItems (Class == 43); keep calendar/contact .msg files as original .msg
                if (GetItemClass(openedItem) != OlMail)
                {
                    return false;
                }

                int countBefore = exportedFiles.Count;
                ExportMailItem(openedItem, sessionDir, usedNames, exportedFiles, nextDepth);
                return exportedFiles.Count > countBefore;
            }
            catch (Exception ex)
            {
                _tempManager.Log("Attached .msg conversion failed (keeping original .msg): " + ex.Message);
                return false;
            }
            finally
            {
                if (openedItem != null)
                {
                    try { openedItem.Close(OlDiscard); } catch { }
                    try { Marshal.FinalReleaseComObject(openedItem); } catch { }
                }

                try
                {
                    if (File.Exists(tempMsgPath))
                    {
                        File.Delete(tempMsgPath);
                    }
                }
                catch { }
            }
        }

        private static bool IsInlineOrHiddenSignatureAttachment(dynamic att, string htmlBodyLower)
        {
            try
            {
                dynamic pa = att.PropertyAccessor;
                if (pa != null)
                {
                    try
                    {
                        object hiddenObj = pa.GetProperty(PR_ATTACHMENT_HIDDEN);
                        if (hiddenObj is bool && (bool)hiddenObj)
                        {
                            return true;
                        }
                    }
                    catch { }

                    try
                    {
                        object cidObj = pa.GetProperty(PR_ATTACH_CONTENT_ID);
                        string cid = cidObj as string;
                        if (!string.IsNullOrEmpty(cid))
                        {
                            string cleanCid = cid.Trim().TrimStart('<').TrimEnd('>').ToLowerInvariant();
                            if (!string.IsNullOrEmpty(cleanCid) && !string.IsNullOrEmpty(htmlBodyLower))
                            {
                                if (htmlBodyLower.Contains("cid:" + cleanCid))
                                {
                                    return true;
                                }
                                int atIdx = cleanCid.IndexOf('@');
                                if (atIdx > 0 && htmlBodyLower.Contains("cid:" + cleanCid.Substring(0, atIdx)))
                                {
                                    return true;
                                }
                            }
                        }
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                string fileName = ((string)att.FileName ?? string.Empty).Trim().ToLowerInvariant();
                if (!string.IsNullOrEmpty(fileName) &&
                    !string.IsNullOrEmpty(htmlBodyLower) &&
                    IsImageExtension(fileName) &&
                    htmlBodyLower.Contains("cid:" + fileName))
                {
                    return true;
                }
            }
            catch { }

            return false;
        }

        private static bool IsAttachmentDragContext(dynamic activeWindow, string downChildClassName)
        {
            try
            {
                if (!string.IsNullOrEmpty(downChildClassName))
                {
                    string cls = downChildClassName.ToLowerInvariant();
                    if (cls.Contains("outlookgrid") || cls.Contains("supergrid"))
                    {
                        return false;
                    }
                }

                dynamic attSelection = activeWindow.AttachmentSelection;
                return attSelection != null && (int)attSelection.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        private static bool IsExplorer(dynamic windowObj)
        {
            try { return (int)windowObj.Class == 34; }
            catch { return false; }
        }

        private static bool IsInspector(dynamic windowObj)
        {
            try { return (int)windowObj.Class == 35; }
            catch { return false; }
        }

        private static int GetItemClass(dynamic item)
        {
            try { return (int)item.Class; }
            catch { return 0; }
        }

        private static bool IsBodyTextEditorClass(string className)
        {
            if (string.IsNullOrEmpty(className)) return false;
            string cls = className.ToLowerInvariant();
            return cls == "_wwg" ||
                   cls.Contains("internet explorer_server") ||
                   cls.Contains("richedit") ||
                   cls.Contains("chrome_renderwidgethosthwnd");
        }

        private static bool IsWordExtension(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return false;
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext == ".doc" || ext == ".docx" || ext == ".rtf";
        }

        private static bool IsExcelExtension(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return false;
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext == ".xls" || ext == ".xlsx" || ext == ".xlsm" || ext == ".xlsb" || ext == ".csv";
        }

        private static bool IsImageExtension(string fileName)
        {
            return ImageToPdfConverter.IsConvertibleImageExtension(fileName);
        }

        private static string SanitizePathSegment(string raw, string fallback, int maxLen)
        {
            string cleaned = InvalidPathCharsRegex.Replace(raw ?? string.Empty, " ");
            cleaned = MultiSpaceRegex.Replace(cleaned, " ").Trim();
            cleaned = cleaned.TrimEnd('.', ' ').TrimStart('.', ' ');

            if (cleaned.Length > maxLen)
            {
                cleaned = cleaned.Substring(0, maxLen).TrimEnd('.', ' ');
            }

            if (string.IsNullOrEmpty(cleaned) || WindowsReservedRegex.IsMatch(cleaned))
            {
                return fallback;
            }

            return cleaned;
        }

        private static string SanitizeFileName(string raw, string fallback)
        {
            string trimmed = (raw ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(trimmed)) return fallback;

            int lastDot = trimmed.LastIndexOf('.');
            if (lastDot > 0 && lastDot < trimmed.Length - 1)
            {
                string rawBase = trimmed.Substring(0, lastDot);
                string rawExt = trimmed.Substring(lastDot + 1);
                string safeExt = Regex.Replace(rawExt, @"[^a-zA-Z0-9_-]", string.Empty);
                if (safeExt.Length > 16) safeExt = safeExt.Substring(0, 16);
                string safeBase = SanitizePathSegment(rawBase, "File", 90);
                return string.IsNullOrEmpty(safeExt) ? safeBase : safeBase + "." + safeExt;
            }

            return SanitizePathSegment(trimmed, fallback, 90);
        }

        private static string DeduplicateFileName(string fileName, HashSet<string> usedNames)
        {
            if (!usedNames.Contains(fileName))
            {
                usedNames.Add(fileName);
                return fileName;
            }

            int lastDot = fileName.LastIndexOf('.');
            string stem = lastDot > 0 ? fileName.Substring(0, lastDot) : fileName;
            string ext = lastDot > 0 ? fileName.Substring(lastDot) : string.Empty;

            for (int n = 2; n < 1000; n++)
            {
                string candidate = string.Format("{0} ({1}){2}", stem, n, ext);
                if (!usedNames.Contains(candidate))
                {
                    usedNames.Add(candidate);
                    return candidate;
                }
            }

            string fallback = string.Format("{0} ({1}){2}", stem, DateTime.UtcNow.Ticks, ext);
            usedNames.Add(fallback);
            return fallback;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            ResetWordApplication();
            ResetExcelApplication();
        }
    }
}
