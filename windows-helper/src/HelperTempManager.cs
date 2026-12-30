using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.Win32;

namespace DragNGoHelper
{
    /// <summary>
    /// Manages temporary files in %TEMP%\Drag-N-Go\web_* with automatic 30-minute
    /// (sysadmin-configurable via GPO) cleanup plus startup and shutdown cleanup.
    /// Zero data ever leaves the user's computer.
    /// </summary>
    internal sealed class HelperTempManager : IDisposable
    {
        public const string TempFolderName = "Drag-N-Go";
        private static readonly Regex InvalidChars = new Regex(@"[\\/:*?""<>|\x00-\x1F]", RegexOptions.Compiled);
        private static readonly Regex MultiSpaces = new Regex(@"\s+", RegexOptions.Compiled);
        private static readonly Regex ReservedNames = new Regex(@"^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

        private readonly string _rootTempDir;
        private readonly int _cleanupIntervalMinutes;
        private Timer _cleanupTimer;
        private bool _disposed;

        public string RootTempDir
        {
            get { return _rootTempDir; }
        }

        public int CleanupIntervalMinutes
        {
            get { return _cleanupIntervalMinutes; }
        }

        public HelperTempManager()
        {
            _rootTempDir = Path.Combine(Path.GetTempPath(), TempFolderName);
            _cleanupIntervalMinutes = ReadCleanupIntervalMinutes();
            EnsureRootExists();
        }

        private static int ReadCleanupIntervalMinutes()
        {
            int val = ReadRegistryDword(Registry.LocalMachine, @"SOFTWARE\Policies\Drag-N-Go", "CleanupIntervalMinutes", -1);
            if (val < 1) val = ReadRegistryDword(Registry.LocalMachine, @"SOFTWARE\Drag-N-Go", "CleanupIntervalMinutes", -1);
            if (val < 1) val = ReadRegistryDword(Registry.CurrentUser, @"SOFTWARE\Drag-N-Go", "CleanupIntervalMinutes", 30);
            if (val < 1) val = 1;
            if (val > 1440) val = 1440;
            return val;
        }

        private static int ReadRegistryDword(RegistryKey root, string subKey, string name, int fallback)
        {
            try
            {
                using (RegistryKey key = root.OpenSubKey(subKey, false))
                {
                    if (key == null) return fallback;
                    object raw = key.GetValue(name);
                    if (raw is int) return (int)raw;
                }
            }
            catch { }
            return fallback;
        }

        public void StartPeriodicCleanup()
        {
            ThreadPool.QueueUserWorkItem(delegate
            {
                if (!_disposed)
                {
                    CleanupExpiredFolders(_cleanupIntervalMinutes);
                }
            });

            long intervalMs = (long)_cleanupIntervalMinutes * 60L * 1000L;
            _cleanupTimer = new Timer(delegate
            {
                if (!_disposed)
                {
                    CleanupExpiredFolders(_cleanupIntervalMinutes);
                }
            }, null, intervalMs, intervalMs);
        }

        public string CreateSessionFolder(string subject)
        {
            EnsureRootExists();
            string stamp = DateTime.UtcNow.ToString("yyyyMMdd_HHmmss_fff");
            string token = Guid.NewGuid().ToString("N").Substring(0, 6);
            string wrapperDir = Path.Combine(_rootTempDir, string.Format("web_{0}_{1}", stamp, token));
            string safeSubject = SanitizeSegment(subject, "Email Export", 80);
            string sessionDir = Path.Combine(wrapperDir, safeSubject);
            Directory.CreateDirectory(sessionDir);
            return sessionDir;
        }

        public static string SanitizeSegment(string raw, string fallback, int maxLen)
        {
            string s = (raw ?? string.Empty);
            s = InvalidChars.Replace(s, " ");
            s = MultiSpaces.Replace(s, " ").Trim();
            s = s.Trim('.', ' ');
            if (s.Length > maxLen)
            {
                s = s.Substring(0, maxLen).TrimEnd('.', ' ');
            }
            if (string.IsNullOrEmpty(s) || ReservedNames.IsMatch(s))
            {
                return fallback;
            }
            return s;
        }

        public static string SanitizeFileName(string raw, string fallback)
        {
            string name = Path.GetFileName((raw ?? string.Empty).Trim());
            if (string.IsNullOrEmpty(name))
            {
                return fallback;
            }

            int dot = name.LastIndexOf('.');
            if (dot > 0 && dot < name.Length - 1)
            {
                string basePart = SanitizeSegment(name.Substring(0, dot), "file", 80);
                string extPart = Regex.Replace(name.Substring(dot + 1), @"[^a-zA-Z0-9_-]", "");
                if (extPart.Length > 16) extPart = extPart.Substring(0, 16);
                return string.IsNullOrEmpty(extPart) ? basePart : (basePart + "." + extPart);
            }

            return SanitizeSegment(name, fallback, 80);
        }

        public void CleanupExpiredFolders(int maxAgeMinutes)
        {
            try
            {
                if (!Directory.Exists(_rootTempDir)) return;
                DateTime cutoffUtc = DateTime.UtcNow.AddMinutes(-maxAgeMinutes);
                string[] dirs = Directory.GetDirectories(_rootTempDir, "web_*");

                for (int i = 0; i < dirs.Length; i++)
                {
                    string dir = dirs[i];
                    try
                    {
                        DateTime newest = GetNewestWriteTimeUtc(dir);
                        if (maxAgeMinutes == 0 || newest <= cutoffUtc)
                        {
                            DeleteDirectorySafe(dir);
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        public void CleanupAllNow()
        {
            CleanupExpiredFolders(0);
        }

        private static DateTime GetNewestWriteTimeUtc(string dirPath)
        {
            DateTime newest = Directory.GetLastWriteTimeUtc(dirPath);
            try
            {
                string[] files = Directory.GetFiles(dirPath, "*", SearchOption.AllDirectories);
                for (int i = 0; i < files.Length; i++)
                {
                    DateTime t = File.GetLastWriteTimeUtc(files[i]);
                    if (t > newest) newest = t;
                }
            }
            catch { }
            return newest;
        }

        private static void DeleteDirectorySafe(string dirPath)
        {
            if (!Directory.Exists(dirPath)) return;
            string[] files = Directory.GetFiles(dirPath, "*", SearchOption.AllDirectories);
            for (int i = 0; i < files.Length; i++)
            {
                try
                {
                    File.SetAttributes(files[i], FileAttributes.Normal);
                    File.Delete(files[i]);
                }
                catch { }
            }
            try
            {
                Directory.Delete(dirPath, true);
            }
            catch { }
        }

        private void EnsureRootExists()
        {
            try
            {
                if (!Directory.Exists(_rootTempDir))
                {
                    Directory.CreateDirectory(_rootTempDir);
                }
            }
            catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_cleanupTimer != null)
            {
                try { _cleanupTimer.Dispose(); } catch { }
                _cleanupTimer = null;
            }
            CleanupExpiredFolders(_cleanupIntervalMinutes);
        }
    }
}
