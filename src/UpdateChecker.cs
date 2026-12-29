using System;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;

namespace OutlookBrowserDrag
{
    internal sealed class UpdateCheckResult
    {
        public bool Success { get; set; }
        public bool UpdateAvailable { get; set; }
        public bool NoReleasesPublishedYet { get; set; }
        public string LatestVersion { get; set; }
        public string ReleasePageUrl { get; set; }
        public string InstallerDownloadUrl { get; set; }
        public string InstallerFileName { get; set; }
        public string ErrorMessage { get; set; }
    }

    /// <summary>
    /// User-triggered GitHub Releases update checker.
    /// Never runs in the background and never transmits any email or user data —
    /// only performs a read-only HTTPS GET to the configured GitHub Releases API when clicked.
    /// </summary>
    internal static class UpdateChecker
    {
        private const SecurityProtocolType Tls12 = (SecurityProtocolType)3072;

        public static UpdateCheckResult CheckForUpdate(string apiUrl)
        {
            UpdateCheckResult result = new UpdateCheckResult();
            result.ReleasePageUrl = VersionInfo.ReleasesPageUrl;

            try
            {
                ServicePointManager.SecurityProtocol |= Tls12;

                string targetUrl = string.IsNullOrEmpty(apiUrl)
                    ? VersionInfo.DefaultLatestReleaseApiUrl
                    : apiUrl;

                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(targetUrl);
                req.Method = "GET";
                req.UserAgent = VersionInfo.ProductName + "/" + VersionInfo.DisplayVersion;
                req.Accept = "application/vnd.github+json";
                req.Timeout = 10000;
                req.ReadWriteTimeout = 10000;

                string json;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream stream = resp.GetResponseStream())
                using (StreamReader reader = new StreamReader(stream))
                {
                    json = reader.ReadToEnd();
                }

                string rawTag = ExtractJsonString(json, "tag_name");
                if (string.IsNullOrEmpty(rawTag))
                {
                    result.Success = false;
                    result.ErrorMessage = "Could not read release version from GitHub.";
                    return result;
                }

                string cleanLatest = NormalizeVersionTag(rawTag);
                string htmlUrl = ExtractJsonString(json, "html_url");
                if (!string.IsNullOrEmpty(htmlUrl))
                {
                    result.ReleasePageUrl = htmlUrl;
                }

                // Look for an .exe setup asset in browser_download_url
                string exeUrl = FindExeAssetDownloadUrl(json);
                if (!string.IsNullOrEmpty(exeUrl))
                {
                    result.InstallerDownloadUrl = exeUrl;
                    try
                    {
                        Uri u = new Uri(exeUrl);
                        result.InstallerFileName = Path.GetFileName(u.LocalPath);
                    }
                    catch
                    {
                        result.InstallerFileName = "Drag-N-Go-Setup-v" + cleanLatest + ".exe";
                    }
                }

                result.Success = true;
                result.LatestVersion = cleanLatest;
                result.UpdateAvailable = IsNewerVersion(cleanLatest, VersionInfo.DisplayVersion);
                return result;
            }
            catch (WebException wex)
            {
                HttpWebResponse httpResp = wex.Response as HttpWebResponse;
                if (httpResp != null && httpResp.StatusCode == HttpStatusCode.NotFound)
                {
                    result.Success = true;
                    result.NoReleasesPublishedYet = true;
                    result.UpdateAvailable = false;
                    result.LatestVersion = VersionInfo.DisplayVersion;
                    return result;
                }

                result.Success = false;
                result.ErrorMessage = "Unable to reach GitHub: " + wex.Message;
                return result;
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.ErrorMessage = "Update check failed: " + ex.Message;
                return result;
            }
        }

        public static string DownloadInstallerToTemp(string downloadUrl, string fileName, string tempRootDir)
        {
            ServicePointManager.SecurityProtocol |= Tls12;

            if (!Directory.Exists(tempRootDir))
            {
                Directory.CreateDirectory(tempRootDir);
            }

            string safeName = string.IsNullOrEmpty(fileName) ? "Drag-N-Go-Setup-Update.exe" : fileName;
            string destPath = Path.Combine(tempRootDir, safeName);

            HttpWebRequest req = (HttpWebRequest)WebRequest.Create(downloadUrl);
            req.Method = "GET";
            req.UserAgent = VersionInfo.ProductName + "/" + VersionInfo.DisplayVersion;
            req.AllowAutoRedirect = true;
            req.Timeout = 30000;
            req.ReadWriteTimeout = 30000;

            using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
            using (Stream inStream = resp.GetResponseStream())
            using (FileStream outStream = new FileStream(destPath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                inStream.CopyTo(outStream);
            }

            return destPath;
        }

        public static bool IsNewerVersion(string candidate, string current)
        {
            Version vCandidate = ParseFlexibleVersion(candidate);
            Version vCurrent = ParseFlexibleVersion(current);
            if (vCandidate == null || vCurrent == null) return false;
            return vCandidate > vCurrent;
        }

        private static string NormalizeVersionTag(string rawTag)
        {
            string s = (rawTag ?? string.Empty).Trim();
            if (s.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                s = s.Substring(1).Trim();
            }
            return s;
        }

        private static Version ParseFlexibleVersion(string text)
        {
            if (string.IsNullOrEmpty(text)) return null;
            Match m = Regex.Match(text, @"(\d+(?:\.\d+){0,3})");
            if (!m.Success) return null;

            string numeric = m.Groups[1].Value;
            if (!numeric.Contains("."))
            {
                numeric = numeric + ".0";
            }

            Version v;
            return Version.TryParse(numeric, out v) ? v : null;
        }

        private static string ExtractJsonString(string json, string propertyName)
        {
            if (string.IsNullOrEmpty(json)) return null;
            string pattern = "\"" + Regex.Escape(propertyName) + "\"\\s*:\\s*\"((?:\\\\.|[^\"\\\\])*)\"";
            Match m = Regex.Match(json, pattern);
            if (!m.Success) return null;
            return Regex.Unescape(m.Groups[1].Value);
        }

        private static string FindExeAssetDownloadUrl(string json)
        {
            if (string.IsNullOrEmpty(json)) return null;
            MatchCollection matches = Regex.Matches(
                json,
                "\"browser_download_url\"\\s*:\\s*\"((?:\\\\.|[^\"\\\\])*)\"",
                RegexOptions.IgnoreCase);

            for (int i = 0; i < matches.Count; i++)
            {
                string url = Regex.Unescape(matches[i].Groups[1].Value);
                if (url.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                {
                    return url;
                }
            }
            return null;
        }
    }
}
