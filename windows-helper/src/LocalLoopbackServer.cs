using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace DragNGoHelper
{
    internal sealed class StagedBatchEventArgs : EventArgs
    {
        public string Subject { get; set; }
        public string SessionDir { get; set; }
        public string[] FilePaths { get; set; }
    }

    /// <summary>
    /// Lightweight, zero-elevation loopback HTTP server bound strictly to 127.0.0.1:47291.
    /// Supports Chrome/Edge Private Network Access (PNA) preflight headers for our allowlisted
    /// Drag-N-Go Web Add-in origins only. Zero admin privileges or netsh URL reservations needed.
    /// </summary>
    internal sealed class LocalLoopbackServer : IDisposable
    {
        public const int Port = 47291;
        private const int MaxPayloadBytes = 120 * 1024 * 1024; // 120 MB safety cap

        private static readonly HashSet<string> AllowedOrigins = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "https://localhost:3000",
            "http://localhost:3000",
            "https://dcharest-andover.github.io"
        };

        private readonly HelperTempManager _tempManager;
        private readonly Action<StagedBatchEventArgs> _onBatchStaged;
        private readonly Action<bool> _onReopenRequested;
        private readonly Action _onHideRequested;
        private TcpListener _listener;
        private Thread _acceptThread;
        private volatile bool _running;

        public LocalLoopbackServer(
            HelperTempManager tempManager,
            Action<StagedBatchEventArgs> onBatchStaged,
            Action<bool> onReopenRequested,
            Action onHideRequested)
        {
            _tempManager = tempManager;
            _onBatchStaged = onBatchStaged;
            _onReopenRequested = onReopenRequested;
            _onHideRequested = onHideRequested;
        }

        public void Start()
        {
            _listener = new TcpListener(IPAddress.Loopback, Port);
            _listener.Start();
            _running = true;

            _acceptThread = new Thread(AcceptLoop);
            _acceptThread.IsBackground = true;
            _acceptThread.Start();
        }

        private void AcceptLoop()
        {
            while (_running)
            {
                try
                {
                    TcpClient client = _listener.AcceptTcpClient();
                    ThreadPool.QueueUserWorkItem(HandleClient, client);
                }
                catch
                {
                    if (!_running) break;
                }
            }
        }

        private void HandleClient(object state)
        {
            TcpClient client = (TcpClient)state;
            try
            {
                client.ReceiveTimeout = 60000;
                client.SendTimeout = 15000;

                using (client)
                using (NetworkStream stream = client.GetStream())
                {
                    string method, path;
                    Dictionary<string, string> headers;
                    byte[] body;

                    if (!ReadHttpRequest(stream, out method, out path, out headers, out body))
                    {
                        return;
                    }

                    string origin = GetHeader(headers, "origin");
                    string allowOrigin = ResolveAllowedOrigin(origin);

                    if (string.Equals(method, "OPTIONS", StringComparison.OrdinalIgnoreCase))
                    {
                        WriteResponse(stream, 204, "No Content", allowOrigin, "text/plain", new byte[0]);
                        return;
                    }

                    // Reject disallowed browser origins
                    if (!string.IsNullOrEmpty(origin) && string.IsNullOrEmpty(allowOrigin))
                    {
                        WriteJson(stream, 403, "Forbidden", null, "{\"ok\":false,\"error\":\"Origin not allowed\"}");
                        return;
                    }

                    if (string.Equals(method, "GET", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/health", StringComparison.OrdinalIgnoreCase))
                    {
                        HelperSettingsConfig cfg = HelperSettingsConfig.Load();
                        string healthJson = string.Format(
                            "{{\"ok\":true,\"app\":\"Drag-N-Go Helper\",\"version\":\"1.0\",\"mode\":\"window\",\"cleanupMinutes\":{0},\"convertEmail\":{1},\"convertWord\":{2},\"convertExcel\":{3},\"convertImages\":{4}}}",
                            cfg.CleanupIntervalMinutes,
                            cfg.ConvertAttachedEmailToPdf ? "true" : "false",
                            cfg.ConvertAttachedWordToPdf ? "true" : "false",
                            cfg.ConvertAttachedExcelToPdf ? "true" : "false",
                            cfg.ConvertAttachedImagesToPdf ? "true" : "false");
                        WriteJson(stream, 200, "OK", allowOrigin, healthJson);
                        return;
                    }

                    // Require our custom CORS-preflighted client header on state-changing POST endpoints
                    string clientHeader = GetHeader(headers, "x-dragngo-client");
                    if (!string.Equals(clientHeader, "1", StringComparison.Ordinal))
                    {
                        WriteJson(stream, 403, "Forbidden", allowOrigin, "{\"ok\":false,\"error\":\"Missing client header\"}");
                        return;
                    }

                    if (string.Equals(method, "POST", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/stage", StringComparison.OrdinalIgnoreCase))
                    {
                        HandleStageRequest(stream, allowOrigin, body);
                        return;
                    }

                    if (string.Equals(method, "POST", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/stage-email", StringComparison.OrdinalIgnoreCase))
                    {
                        HandleStageEmailRequest(stream, allowOrigin, body);
                        return;
                    }

                    if (string.Equals(method, "POST", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/reopen", StringComparison.OrdinalIgnoreCase))
                    {
                        if (_onReopenRequested != null) _onReopenRequested(false);
                        WriteJson(stream, 200, "OK", allowOrigin, "{\"ok\":true}");
                        return;
                    }

                    if (string.Equals(method, "POST", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/open-folder", StringComparison.OrdinalIgnoreCase))
                    {
                        if (_onReopenRequested != null) _onReopenRequested(true);
                        WriteJson(stream, 200, "OK", allowOrigin, "{\"ok\":true}");
                        return;
                    }

                    if (string.Equals(method, "POST", StringComparison.OrdinalIgnoreCase) &&
                        string.Equals(path, "/hide", StringComparison.OrdinalIgnoreCase))
                    {
                        if (_onHideRequested != null) _onHideRequested();
                        WriteJson(stream, 200, "OK", allowOrigin, "{\"ok\":true}");
                        return;
                    }

                    WriteJson(stream, 404, "Not Found", allowOrigin, "{\"ok\":false,\"error\":\"Not found\"}");
                }
            }
            catch
            {
                // Ignore broken client socket
            }
        }

        private void HandleStageRequest(NetworkStream stream, string allowOrigin, byte[] body)
        {
            try
            {
                string json = Encoding.UTF8.GetString(body);
                JavaScriptSerializer serializer = new JavaScriptSerializer();
                serializer.MaxJsonLength = MaxPayloadBytes;
                Dictionary<string, object> payload = serializer.Deserialize<Dictionary<string, object>>(json);

                if (payload == null || !payload.ContainsKey("files"))
                {
                    WriteJson(stream, 400, "Bad Request", allowOrigin, "{\"ok\":false,\"error\":\"Missing files array\"}");
                    return;
                }

                string subject = payload.ContainsKey("subject") && payload["subject"] != null
                    ? Convert.ToString(payload["subject"])
                    : "Email Export";

                IList filesRaw = payload["files"] as IList;
                if (filesRaw == null || filesRaw.Count == 0)
                {
                    WriteJson(stream, 400, "Bad Request", allowOrigin, "{\"ok\":false,\"error\":\"No files supplied\"}");
                    return;
                }

                string sessionDir = _tempManager.CreateSessionFolder(subject);
                List<string> savedPaths = new List<string>();
                HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                for (int i = 0; i < filesRaw.Count; i++)
                {
                    IDictionary item = filesRaw[i] as IDictionary;
                    if (item == null) continue;

                    string rawName = item.Contains("name") && item["name"] != null
                        ? Convert.ToString(item["name"])
                        : string.Format("file_{0}.bin", i + 1);
                    string b64 = item.Contains("base64") && item["base64"] != null
                        ? Convert.ToString(item["base64"])
                        : string.Empty;

                    byte[] bytes = Convert.FromBase64String(b64);
                    string safeName = DeduplicateName(HelperTempManager.SanitizeFileName(rawName, "file.bin"), usedNames);
                    string fullPath = Path.Combine(sessionDir, safeName);
                    File.WriteAllBytes(fullPath, bytes);
                    savedPaths.Add(fullPath);
                }

                if (savedPaths.Count == 0)
                {
                    WriteJson(stream, 400, "Bad Request", allowOrigin, "{\"ok\":false,\"error\":\"No valid files decoded\"}");
                    return;
                }

                if (_onBatchStaged != null)
                {
                    _onBatchStaged(new StagedBatchEventArgs
                    {
                        Subject = subject,
                        SessionDir = sessionDir,
                        FilePaths = savedPaths.ToArray()
                    });
                }

                Dictionary<string, object> resp = new Dictionary<string, object>();
                resp["ok"] = true;
                resp["fileCount"] = savedPaths.Count;
                resp["folderName"] = Path.GetFileName(sessionDir);
                WriteJson(stream, 200, "OK", allowOrigin, serializer.Serialize(resp));
            }
            catch (Exception ex)
            {
                JavaScriptSerializer serializer = new JavaScriptSerializer();
                Dictionary<string, object> err = new Dictionary<string, object>();
                err["ok"] = false;
                err["error"] = ex.Message;
                WriteJson(stream, 500, "Internal Server Error", allowOrigin, serializer.Serialize(err));
            }
        }

        private void HandleStageEmailRequest(NetworkStream stream, string allowOrigin, byte[] body)
        {
            try
            {
                string json = Encoding.UTF8.GetString(body);
                JavaScriptSerializer serializer = new JavaScriptSerializer();
                serializer.MaxJsonLength = MaxPayloadBytes;
                Dictionary<string, object> payload = serializer.Deserialize<Dictionary<string, object>>(json);

                if (payload == null)
                {
                    WriteJson(stream, 400, "Bad Request", allowOrigin, "{\"ok\":false,\"error\":\"Invalid JSON payload\"}");
                    return;
                }

                string subject = payload.ContainsKey("subject") && payload["subject"] != null
                    ? Convert.ToString(payload["subject"])
                    : "Email Export";

                // Use the Helper's Registry/GPO Export Options as the single source of truth
                HelperSettingsConfig cfg = HelperSettingsConfig.Load();
                bool convertWord = cfg.ConvertAttachedWordToPdf;
                bool convertExcel = cfg.ConvertAttachedExcelToPdf;
                bool convertImages = cfg.ConvertAttachedImagesToPdf;

                string sessionDir = _tempManager.CreateSessionFolder(subject);
                List<string> savedPaths = new List<string>();
                HashSet<string> usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // 1. Convert email HTML docs (main email + any converted attached .msg/.eml) to crisp vector PDFs
                if (payload.ContainsKey("htmlDocs"))
                {
                    IList htmlDocs = payload["htmlDocs"] as IList;
                    if (htmlDocs != null)
                    {
                        for (int i = 0; i < htmlDocs.Count; i++)
                        {
                            IDictionary docItem = htmlDocs[i] as IDictionary;
                            if (docItem == null) continue;
                            string rawName = docItem.Contains("name") && docItem["name"] != null
                                ? Convert.ToString(docItem["name"])
                                : "Email.pdf";
                            string html = docItem.Contains("html") && docItem["html"] != null
                                ? Convert.ToString(docItem["html"])
                                : string.Empty;
                            if (!rawName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                            {
                                rawName = rawName + ".pdf";
                            }
                            string safePdfName = DeduplicateName(HelperTempManager.SanitizeFileName(rawName, "Email.pdf"), usedNames);
                            string pdfPath = Path.Combine(sessionDir, safePdfName);
                            if (NativePdfConverter.TryConvertHtmlToPdf(html, pdfPath))
                            {
                                savedPaths.Add(pdfPath);
                            }
                        }
                    }
                }

                // 2. Save & optionally convert binary attachments (native Word COM / Excel COM / WIC images)
                if (payload.ContainsKey("attachments"))
                {
                    IList atts = payload["attachments"] as IList;
                    if (atts != null)
                    {
                        string scratchDir = Path.Combine(sessionDir, "_src");
                        for (int i = 0; i < atts.Count; i++)
                        {
                            IDictionary att = atts[i] as IDictionary;
                            if (att == null) continue;

                            string rawName = att.Contains("name") && att["name"] != null
                                ? Convert.ToString(att["name"])
                                : string.Format("attachment_{0}.bin", i + 1);
                            string b64 = att.Contains("base64") && att["base64"] != null
                                ? Convert.ToString(att["base64"])
                                : string.Empty;

                            byte[] bytes = Convert.FromBase64String(b64);
                            string cleanOrigName = HelperTempManager.SanitizeFileName(rawName, "attachment.bin");
                            string ext = Path.GetExtension(cleanOrigName);

                            bool wantWord = convertWord && NativePdfConverter.IsWordExtension(ext);
                            bool wantExcel = convertExcel && NativePdfConverter.IsExcelExtension(ext);
                            bool wantImg = convertImages && NativePdfConverter.IsImageExtension(ext);

                            if (wantWord || wantExcel || wantImg)
                            {
                                Directory.CreateDirectory(scratchDir);
                                string tempSrc = Path.Combine(scratchDir, string.Format("{0}_{1}", i, cleanOrigName));
                                File.WriteAllBytes(tempSrc, bytes);

                                string baseNoExt = Path.GetFileNameWithoutExtension(cleanOrigName);
                                string pdfName = DeduplicateName(HelperTempManager.SanitizeFileName(baseNoExt + ".pdf", "Converted.pdf"), usedNames);
                                string pdfPath = Path.Combine(sessionDir, pdfName);

                                bool ok = false;
                                if (wantWord) ok = NativePdfConverter.TryConvertWordFileToPdf(tempSrc, pdfPath);
                                else if (wantExcel) ok = NativePdfConverter.TryConvertExcelFileToPdf(tempSrc, pdfPath);
                                else if (wantImg) ok = NativePdfConverter.TryConvertImageFileToPdf(tempSrc, pdfPath);

                                if (ok)
                                {
                                    savedPaths.Add(pdfPath);
                                    continue;
                                }
                            }

                            // Keep original attachment format (unchecked or safe fallback)
                            string safeOrig = DeduplicateName(cleanOrigName, usedNames);
                            string outPath = Path.Combine(sessionDir, safeOrig);
                            File.WriteAllBytes(outPath, bytes);
                            savedPaths.Add(outPath);
                        }

                        try
                        {
                            if (Directory.Exists(scratchDir)) Directory.Delete(scratchDir, true);
                        }
                        catch { }
                    }
                }

                if (savedPaths.Count == 0)
                {
                    WriteJson(stream, 400, "Bad Request", allowOrigin, "{\"ok\":false,\"error\":\"No files generated\"}");
                    return;
                }

                if (_onBatchStaged != null)
                {
                    _onBatchStaged(new StagedBatchEventArgs
                    {
                        Subject = subject,
                        SessionDir = sessionDir,
                        FilePaths = savedPaths.ToArray()
                    });
                }

                Dictionary<string, object> resp = new Dictionary<string, object>();
                resp["ok"] = true;
                resp["fileCount"] = savedPaths.Count;
                resp["folderName"] = Path.GetFileName(sessionDir);
                WriteJson(stream, 200, "OK", allowOrigin, serializer.Serialize(resp));
            }
            catch (Exception ex)
            {
                JavaScriptSerializer serializer = new JavaScriptSerializer();
                Dictionary<string, object> err = new Dictionary<string, object>();
                err["ok"] = false;
                err["error"] = ex.Message;
                WriteJson(stream, 500, "Internal Server Error", allowOrigin, serializer.Serialize(err));
            }
        }

        private static string DeduplicateName(string name, HashSet<string> used)
        {
            if (!used.Contains(name))
            {
                used.Add(name);
                return name;
            }
            string baseName = Path.GetFileNameWithoutExtension(name);
            string ext = Path.GetExtension(name);
            for (int i = 2; i < 1000; i++)
            {
                string cand = string.Format("{0} ({1}){2}", baseName, i, ext);
                if (!used.Contains(cand))
                {
                    used.Add(cand);
                    return cand;
                }
            }
            return name;
        }

        private static string ResolveAllowedOrigin(string origin)
        {
            if (string.IsNullOrEmpty(origin)) return null;
            if (AllowedOrigins.Contains(origin)) return origin;
            return null;
        }

        private static string GetHeader(Dictionary<string, string> headers, string key)
        {
            string val;
            return headers.TryGetValue(key, out val) ? val : string.Empty;
        }

        private static bool ReadHttpRequest(
            NetworkStream stream,
            out string method,
            out string path,
            out Dictionary<string, string> headers,
            out byte[] body)
        {
            method = string.Empty;
            path = string.Empty;
            headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            body = new byte[0];

            MemoryStream headerBuf = new MemoryStream();
            byte[] buf = new byte[4096];
            int headerEndIndex = -1;
            int totalRead = 0;

            while (headerEndIndex < 0 && totalRead < 65536)
            {
                int n = stream.Read(buf, 0, buf.Length);
                if (n <= 0) return false;
                headerBuf.Write(buf, 0, n);
                totalRead += n;

                byte[] arr = headerBuf.ToArray();
                headerEndIndex = FindHeaderTerminator(arr);
            }

            if (headerEndIndex < 0) return false;

            byte[] allSoFar = headerBuf.ToArray();
            string headerText = Encoding.ASCII.GetString(allSoFar, 0, headerEndIndex);
            string[] lines = headerText.Split(new string[] { "\r\n" }, StringSplitOptions.None);
            if (lines.Length == 0) return false;

            string[] reqLine = lines[0].Split(' ');
            if (reqLine.Length < 2) return false;
            method = reqLine[0].Trim();
            string rawUrl = reqLine[1].Trim();
            int qIdx = rawUrl.IndexOf('?');
            path = qIdx >= 0 ? rawUrl.Substring(0, qIdx) : rawUrl;

            for (int i = 1; i < lines.Length; i++)
            {
                int colon = lines[i].IndexOf(':');
                if (colon > 0)
                {
                    string k = lines[i].Substring(0, colon).Trim().ToLowerInvariant();
                    string v = lines[i].Substring(colon + 1).Trim();
                    headers[k] = v;
                }
            }

            int contentLength = 0;
            string clStr = GetHeader(headers, "content-length");
            if (!string.IsNullOrEmpty(clStr))
            {
                int.TryParse(clStr, out contentLength);
            }

            if (contentLength < 0 || contentLength > MaxPayloadBytes)
            {
                return false;
            }

            int bodyOffset = headerEndIndex + 4;
            int alreadyHave = allSoFar.Length - bodyOffset;
            if (contentLength == 0)
            {
                return true;
            }

            body = new byte[contentLength];
            int copied = Math.Min(alreadyHave, contentLength);
            if (copied > 0)
            {
                Buffer.BlockCopy(allSoFar, bodyOffset, body, 0, copied);
            }

            int remaining = contentLength - copied;
            int writePos = copied;
            while (remaining > 0)
            {
                int n = stream.Read(body, writePos, remaining);
                if (n <= 0) return false;
                writePos += n;
                remaining -= n;
            }

            return true;
        }

        private static int FindHeaderTerminator(byte[] data)
        {
            for (int i = 0; i <= data.Length - 4; i++)
            {
                if (data[i] == 13 && data[i + 1] == 10 && data[i + 2] == 13 && data[i + 3] == 10)
                {
                    return i;
                }
            }
            return -1;
        }

        private static void WriteJson(NetworkStream stream, int statusCode, string reason, string allowOrigin, string json)
        {
            byte[] payload = Encoding.UTF8.GetBytes(json);
            WriteResponse(stream, statusCode, reason, allowOrigin, "application/json; charset=utf-8", payload);
        }

        private static void WriteResponse(
            NetworkStream stream,
            int statusCode,
            string reason,
            string allowOrigin,
            string contentType,
            byte[] body)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendFormat("HTTP/1.1 {0} {1}\r\n", statusCode, reason);
            if (!string.IsNullOrEmpty(allowOrigin))
            {
                sb.AppendFormat("Access-Control-Allow-Origin: {0}\r\n", allowOrigin);
                sb.Append("Access-Control-Allow-Methods: GET, POST, OPTIONS\r\n");
                sb.Append("Access-Control-Allow-Headers: Content-Type, X-DragNGo-Client\r\n");
                sb.Append("Access-Control-Allow-Private-Network: true\r\n");
                sb.Append("Access-Control-Max-Age: 86400\r\n");
                sb.Append("Vary: Origin\r\n");
            }
            sb.AppendFormat("Content-Type: {0}\r\n", contentType);
            sb.AppendFormat("Content-Length: {0}\r\n", body.Length);
            sb.Append("Connection: close\r\n\r\n");

            byte[] headerBytes = Encoding.ASCII.GetBytes(sb.ToString());
            stream.Write(headerBytes, 0, headerBytes.Length);
            if (body.Length > 0)
            {
                stream.Write(body, 0, body.Length);
            }
            stream.Flush();
        }

        public void Dispose()
        {
            _running = false;
            if (_listener != null)
            {
                try { _listener.Stop(); } catch { }
                _listener = null;
            }
        }
    }
}
