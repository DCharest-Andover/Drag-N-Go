using System;
using System.IO;
using System.Threading;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Manages local-only temporary files inside the current user's %TEMP%\Drag-N-Go folder.
    /// Cleans up expired files on a sysadmin-configurable interval (default 30 min),
    /// as well as on Outlook startup and shutdown. Zero data leaves the local PC.
    /// </summary>
    internal sealed class TempFileManager : IDisposable
    {
        public const string TempFolderName = "Drag-N-Go";

        private readonly AddinConfig _config;
        private readonly string _rootTempDir;
        private readonly object _logLock = new object();
        private Timer _cleanupTimer;
        private bool _disposed;

        public string RootTempDir
        {
            get { return _rootTempDir; }
        }

        public TempFileManager(AddinConfig config)
        {
            _config = config;
            _rootTempDir = Path.Combine(Path.GetTempPath(), TempFolderName);
            EnsureRootDirExists();
        }

        public void StartPeriodicCleanup()
        {
            if (_config.CleanupOnStartup)
            {
                // Run startup cleanup asynchronously so it adds 0 ms to Outlook's startup time
                ThreadPool.QueueUserWorkItem(delegate
                {
                    if (!_disposed)
                    {
                        CleanupExpiredFolders(_config.MaxFileAgeMinutes, "startup");
                    }
                });
            }

            long intervalMs = (long)_config.CleanupIntervalMinutes * 60L * 1000L;
            _cleanupTimer = new Timer(OnCleanupTimerTick, null, intervalMs, intervalMs);
            Log(string.Format("Periodic cleanup timer started (every {0} min, max age {1} min).",
                _config.CleanupIntervalMinutes, _config.MaxFileAgeMinutes));
        }

        public void CleanupOnShutdown()
        {
            if (!_config.CleanupOnShutdown) return;
            CleanupExpiredFolders(_config.ShutdownMinAgeMinutes, "shutdown");
        }

        /// <summary>
        /// Creates a fresh isolated subfolder under %TEMP%\Drag-N-Go for a single drag gesture
        /// so exported files keep their exact clean original filenames (no GUIDs in filenames).
        /// </summary>
        public string CreateDragSessionFolder()
        {
            EnsureRootDirExists();
            string stamp = DateTime.UtcNow.ToString("yyyyMMdd_HHmmss_fff");
            string token = Guid.NewGuid().ToString("N").Substring(0, 6);
            string sessionDir = Path.Combine(_rootTempDir, string.Format("drag_{0}_{1}", stamp, token));
            Directory.CreateDirectory(sessionDir);
            return sessionDir;
        }

        private void OnCleanupTimerTick(object state)
        {
            if (_disposed) return;
            CleanupExpiredFolders(_config.MaxFileAgeMinutes, "interval");
        }

        public void CleanupExpiredFolders(int maxAgeMinutes, string reason)
        {
            try
            {
                if (!Directory.Exists(_rootTempDir)) return;

                DateTime cutoffUtc = DateTime.UtcNow.AddMinutes(-maxAgeMinutes);
                string[] dirs = Directory.GetDirectories(_rootTempDir, "drag_*");
                int deletedDirs = 0;

                for (int i = 0; i < dirs.Length; i++)
                {
                    string dir = dirs[i];
                    try
                    {
                        DateTime lastWriteUtc = GetNewestWriteTimeUtc(dir);
                        if (maxAgeMinutes == 0 || lastWriteUtc <= cutoffUtc)
                        {
                            DeleteDirectorySafe(dir);
                            deletedDirs++;
                        }
                    }
                    catch
                    {
                        // Skip locked files (e.g., browser still reading/uploading a dropped file);
                        // they will be cleaned on the next interval or Outlook start.
                    }
                }

                if (deletedDirs > 0)
                {
                    Log(string.Format("Cleanup ({0}): removed {1} temp drag folder(s).", reason, deletedDirs));
                }
            }
            catch
            {
                // Never throw from background cleanup
            }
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
            catch
            {
                // Fall back to directory timestamp
            }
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
                catch
                {
                    // File is currently locked by another process (e.g., browser)
                }
            }

            try
            {
                Directory.Delete(dirPath, true);
            }
            catch
            {
                // Directory still contains a locked file; retry next cycle
            }
        }

        private void EnsureRootDirExists()
        {
            try
            {
                if (!Directory.Exists(_rootTempDir))
                {
                    Directory.CreateDirectory(_rootTempDir);
                }
            }
            catch
            {
                // Ignore
            }
        }

        public void Log(string message)
        {
            if (!_config.EnableDiagnosticLog) return;
            try
            {
                lock (_logLock)
                {
                    EnsureRootDirExists();
                    string logPath = Path.Combine(_rootTempDir, "addin.log");
                    string line = string.Format("[{0:yyyy-MM-dd HH:mm:ss.fff}] {1}{2}",
                        DateTime.Now, message, Environment.NewLine);
                    File.AppendAllText(logPath, line);
                }
            }
            catch
            {
                // Never fail on diagnostic logging
            }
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
        }
    }
}
