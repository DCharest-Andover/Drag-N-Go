using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace DragNGoHelper
{
    internal static class Program
    {
        [DllImport("shcore.dll")]
        private static extern int SetProcessDpiAwareness(int value);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private const int PROCESS_PER_MONITOR_DPI_AWARE = 2;

        [STAThread]
        private static void Main()
        {
            try { SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE); }
            catch
            {
                try { SetProcessDPIAware(); } catch { }
            }

            string mutexName = "Local\\DragNGoLocalHelper_" + Environment.UserName;
            bool createdNew;
            using (Mutex mutex = new Mutex(true, mutexName, out createdNew))
            {
                if (!createdNew)
                {
                    // Already running for this user
                    return;
                }

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new HelperTrayContext());
            }
        }
    }

    internal sealed class HelperTrayContext : ApplicationContext
    {
        private readonly HelperTempManager _tempManager;
        private readonly DragPillForm _pillForm;
        private readonly LocalLoopbackServer _server;
        private readonly NotifyIcon _trayIcon;
        private readonly ToolStripMenuItem _mnuShowLast;

        private StagedBatchEventArgs _lastBatch;

        public HelperTrayContext()
        {
            _tempManager = new HelperTempManager();
            _tempManager.StartPeriodicCleanup();

            _pillForm = new DragPillForm(OpenSettingsDialog);
            // Ensure handle is created on STA UI thread so BeginInvoke always works
            IntPtr h = _pillForm.Handle;
            if (h == IntPtr.Zero) { }

            ContextMenuStrip menu = new ContextMenuStrip();

            ToolStripMenuItem mnuHeader = new ToolStripMenuItem("Drag-N-Go Helper v1.0 (Active)");
            mnuHeader.Enabled = false;
            menu.Items.Add(mnuHeader);
            menu.Items.Add(new ToolStripSeparator());

            _mnuShowLast = new ToolStripMenuItem("Show Last Drag Window");
            _mnuShowLast.Enabled = false;
            _mnuShowLast.Click += delegate { ShowLastPill(false); };
            menu.Items.Add(_mnuShowLast);

            ToolStripMenuItem mnuSettings = new ToolStripMenuItem("Settings...");
            mnuSettings.Click += delegate { OpenSettingsDialog(); };
            menu.Items.Add(mnuSettings);

            ToolStripMenuItem mnuOpenTemp = new ToolStripMenuItem("Open Temp Folder");
            mnuOpenTemp.Click += delegate
            {
                try
                {
                    if (!Directory.Exists(_tempManager.RootTempDir))
                    {
                        Directory.CreateDirectory(_tempManager.RootTempDir);
                    }
                    Process.Start("explorer.exe", "\"" + _tempManager.RootTempDir + "\"");
                }
                catch { }
            };
            menu.Items.Add(mnuOpenTemp);

            ToolStripMenuItem mnuCleanNow = new ToolStripMenuItem("Clean Temp Files Now");
            mnuCleanNow.Click += delegate { _tempManager.CleanupAllNow(); };
            menu.Items.Add(mnuCleanNow);

            menu.Items.Add(new ToolStripSeparator());

            ToolStripMenuItem mnuExit = new ToolStripMenuItem("Exit Drag-N-Go Helper");
            mnuExit.Click += delegate { ExitThread(); };
            menu.Items.Add(mnuExit);

            _trayIcon = new NotifyIcon();
            _trayIcon.Icon = HelperIconRenderer.CreateTrayIcon(32);
            _trayIcon.Text = "Drag-N-Go Helper — Ready for Outlook Web / New Outlook";
            _trayIcon.ContextMenuStrip = menu;
            _trayIcon.Visible = true;
            _trayIcon.DoubleClick += delegate { ShowLastPill(false); };

            _server = new LocalLoopbackServer(_tempManager, OnBatchStagedFromWorker, OnReopenFromWorker, OnHideFromWorker);
            try
            {
                _server.Start();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Drag-N-Go Helper could not listen on 127.0.0.1:" + LocalLoopbackServer.Port + "\r\n\r\n" + ex.Message,
                    "Drag-N-Go Helper",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }

        private void OnBatchStagedFromWorker(StagedBatchEventArgs batch)
        {
            _lastBatch = batch;
            try
            {
                _pillForm.BeginInvoke(new Action(delegate
                {
                    _mnuShowLast.Enabled = true;
                    _pillForm.ShowBatch(batch.Subject, batch.SessionDir, batch.FilePaths, true);
                }));
            }
            catch { }
        }

        private void OnReopenFromWorker(bool openExplorer)
        {
            try
            {
                _pillForm.BeginInvoke(new Action(delegate
                {
                    ShowLastPill(openExplorer);
                }));
            }
            catch { }
        }

        private void OnHideFromWorker()
        {
            try
            {
                _pillForm.BeginInvoke(new Action(delegate
                {
                    if (_pillForm.Visible)
                    {
                        _pillForm.HideDragWindow();
                    }
                }));
            }
            catch { }
        }

        private HelperSettingsDialog _settingsDialog;

        private void OpenSettingsDialog()
        {
            try
            {
                if (_settingsDialog != null && !_settingsDialog.IsDisposed)
                {
                    _settingsDialog.BringToFront();
                    _settingsDialog.Activate();
                    return;
                }
                _settingsDialog = new HelperSettingsDialog(_tempManager);
                _settingsDialog.Show();
                _settingsDialog.BringToFront();
                _settingsDialog.Activate();
            }
            catch { }
        }

        private void ShowLastPill(bool openExplorer)
        {
            if (_lastBatch == null) return;
            if (openExplorer)
            {
                _pillForm.OpenSessionInExplorer();
            }
            else
            {
                _pillForm.ShowBatch(_lastBatch.Subject, _lastBatch.SessionDir, _lastBatch.FilePaths, true);
            }
        }

        protected override void ExitThreadCore()
        {
            try { _server.Dispose(); } catch { }
            try { _pillForm.Close(); _pillForm.Dispose(); } catch { }
            try { _trayIcon.Visible = false; _trayIcon.Dispose(); } catch { }
            try { _tempManager.Dispose(); } catch { }
            base.ExitThreadCore();
        }
    }
}
