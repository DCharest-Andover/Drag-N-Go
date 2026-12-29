using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Drag-N-Go Classic Outlook COM Add-in (ProgId: OutlookBrowserDrag.Connect).
    /// - Places a minimal "Drag-N-Go" Active/Paused toggle button and an icon-only
    ///   Settings gear button on the right side of the Classic Outlook Home & Message ribbons.
    /// - Intercepts dragging emails/attachments out of Outlook, exports them locally to
    ///   %TEMP%\Drag-N-Go, and wires up a Windows CF_HDROP drag so web browsers accept
    ///   the drop natively. Zero email data ever leaves the local computer.
    /// </summary>
    [ComVisible(true)]
    [Guid("7C5A8E41-3B19-4F2C-9E6D-2A8D1C4B7F10")]
    [ProgId("OutlookBrowserDrag.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _outlookApp;
        private object _ribbonUI;
        private AddinConfig _config;
        private TempFileManager _tempManager;
        private OutlookItemExporter _exporter;
        private DragInterceptor _dragInterceptor;
        private Control _staHostControl;
        private bool _started;
        private bool _isActive = true;

        public void OnConnection(
            object Application,
            ext_ConnectMode ConnectMode,
            object AddInInst,
            ref Array custom)
        {
            try
            {
                _outlookApp = Application;
                _config = AddinConfig.Load();
                _tempManager = new TempFileManager(_config);
                _tempManager.Log("OnConnection called (mode=" + ConnectMode + ").");

                if (ConnectMode != ext_ConnectMode.ext_cm_Startup)
                {
                    InitializeRuntime();
                }
            }
            catch
            {
                // Never crash Outlook during add-in load
            }
        }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                InitializeRuntime();
            }
            catch
            {
                // Never crash Outlook during startup
            }
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
            ShutdownRuntime("OnBeginShutdown");
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            ShutdownRuntime("OnDisconnection:" + RemoveMode);
        }

        // =====================================================================
        // IRibbonExtensibility — Clean "Drag-N-Go" toggle + icon-only Settings gear
        // =====================================================================

        public string GetCustomUI(string RibbonID)
        {
            if (string.Equals(RibbonID, "Microsoft.Outlook.Explorer", StringComparison.OrdinalIgnoreCase))
            {
                return BuildRibbonXml("TabMail");
            }
            if (string.Equals(RibbonID, "Microsoft.Outlook.Mail.Read", StringComparison.OrdinalIgnoreCase))
            {
                return BuildRibbonXml("TabReadMessage");
            }
            return null;
        }

        private static string BuildRibbonXml(string tabIdMso)
        {
            return
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"OnRibbonLoad\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab idMso=\"" + tabIdMso + "\">" +
                "        <group id=\"DragNGoGroup\" label=\"Drag-N-Go\" getImage=\"GetButtonImage\">" +
                "          <splitButton id=\"DragNGoSplit\" size=\"large\">" +
                "            <toggleButton id=\"DragNGoToggle\" enabled=\"true\" " +
                "              getLabel=\"GetButtonLabel\" " +
                "              getScreentip=\"GetButtonScreentip\" " +
                "              getSupertip=\"GetButtonSupertip\" " +
                "              getPressed=\"GetButtonPressed\" " +
                "              getImage=\"GetButtonImage\" " +
                "              onAction=\"OnToggleActive\" />" +
                "            <menu id=\"DragNGoMenu\">" +
                "              <button id=\"DragNGoSettingsButton\" " +
                "                label=\"Settings...\" " +
                "                screentip=\"Drag-N-Go Settings\" " +
                "                supertip=\"Configure .msg conversion, view version and changelog, or check for updates.\" " +
                "                getImage=\"GetSettingsImage\" " +
                "                onAction=\"OnSettingsClick\" />" +
                "            </menu>" +
                "          </splitButton>" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
        }

        public void OnRibbonLoad(object ribbonUI)
        {
            _ribbonUI = ribbonUI;
        }

        public string GetButtonLabel(object control)
        {
            return _isActive ? "Drag-N-Go" : "Paused";
        }

        public string GetButtonScreentip(object control)
        {
            return _isActive
                ? "Drag-N-Go v" + VersionInfo.DisplayVersion + " (Active)"
                : "Drag-N-Go v" + VersionInfo.DisplayVersion + " (Paused)";
        }

        public string GetButtonSupertip(object control)
        {
            if (_isActive)
            {
                return "Active: Drag any email or attachment out of Outlook directly into a web browser. " +
                       "Files are saved temporarily to %TEMP%\\Drag-N-Go and cleaned automatically. Click to pause.";
            }
            return "Paused: Drag-N-Go is currently paused. Click to re-enable dragging emails and attachments into web browsers.";
        }

        public bool GetButtonPressed(object control)
        {
            return _isActive;
        }

        public object GetButtonImage(object control)
        {
            try
            {
                return RibbonIconRenderer.CreateRibbonPictureDisp(_isActive);
            }
            catch (Exception ex)
            {
                if (_tempManager != null)
                {
                    _tempManager.Log("GetButtonImage error: " + ex.Message);
                }
                return null;
            }
        }

        public void OnToggleActive(object control, bool pressed)
        {
            _isActive = pressed;
            if (_dragInterceptor != null)
            {
                _dragInterceptor.IsPaused = !_isActive;
            }
            InvalidateRibbon();
        }

        public object GetSettingsImage(object control)
        {
            try
            {
                return RibbonIconRenderer.CreateSettingsGearPictureDisp();
            }
            catch
            {
                return null;
            }
        }

        public void OnSettingsClick(object control)
        {
            try
            {
                if (_config == null)
                {
                    _config = AddinConfig.Load();
                }

                bool quitRequested = false;
                using (SettingsDialog dlg = new SettingsDialog(_config, _tempManager, _isActive, delegate { quitRequested = true; }))
                {
                    dlg.ShowDialog();
                }

                if (quitRequested && _outlookApp != null)
                {
                    // Defer Quit() slightly on Outlook's STA message loop after ShowDialog has fully exited
                    if (_staHostControl != null && _staHostControl.IsHandleCreated && !_staHostControl.IsDisposed)
                    {
                        _staHostControl.BeginInvoke(new Action(delegate
                        {
                            try
                            {
                                dynamic app = _outlookApp;
                                app.Quit();
                            }
                            catch { }
                        }));
                    }
                    else
                    {
                        try
                        {
                            dynamic app = _outlookApp;
                            app.Quit();
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                if (_tempManager != null)
                {
                    _tempManager.Log("OnSettingsClick error: " + ex.Message);
                }
            }
        }

        private void InvalidateRibbon()
        {
            try
            {
                if (_ribbonUI != null)
                {
                    dynamic ui = _ribbonUI;
                    ui.Invalidate();
                }
            }
            catch
            {
                // Ignore ribbon invalidation errors
            }
        }

        // =====================================================================
        // Runtime Lifecycle
        // =====================================================================

        private void InitializeRuntime()
        {
            if (_started || _outlookApp == null) return;
            _started = true;

            if (_config == null)
            {
                _config = AddinConfig.Load();
            }
            if (_tempManager == null)
            {
                _tempManager = new TempFileManager(_config);
            }

            // Create an invisible WinForms Control on Outlook's STA UI thread for marshaling & DoDragDrop
            _staHostControl = new Control();
            IntPtr unusedHandle = _staHostControl.Handle;
            if (unusedHandle == IntPtr.Zero)
            {
                _tempManager.Log("Warning: STA host control handle was not created.");
            }

            _tempManager.StartPeriodicCleanup();
            _exporter = new OutlookItemExporter(_outlookApp, _config, _tempManager);
            _dragInterceptor = new DragInterceptor(_staHostControl, _exporter, _tempManager);
            _dragInterceptor.IsPaused = !_isActive;
            _dragInterceptor.Start();

            InvalidateRibbon();
            _tempManager.Log("Drag-N-Go v" + VersionInfo.DisplayVersion + " runtime initialized cleanly.");
        }

        private void ShutdownRuntime(string source)
        {
            try
            {
                if (_tempManager != null)
                {
                    _tempManager.Log("Shutting down (" + source + ")...");
                }

                if (_dragInterceptor != null)
                {
                    _dragInterceptor.Dispose();
                    _dragInterceptor = null;
                }

                if (_exporter != null)
                {
                    _exporter.Dispose();
                    _exporter = null;
                }

                if (_staHostControl != null)
                {
                    try { _staHostControl.Dispose(); } catch { }
                    _staHostControl = null;
                }

                if (_tempManager != null)
                {
                    _tempManager.CleanupOnShutdown();
                    _tempManager.Dispose();
                    _tempManager = null;
                }

                if (_ribbonUI != null)
                {
                    try { Marshal.ReleaseComObject(_ribbonUI); } catch { }
                    _ribbonUI = null;
                }

                if (_outlookApp != null)
                {
                    try { Marshal.ReleaseComObject(_outlookApp); } catch { }
                    _outlookApp = null;
                }

                _started = false;
            }
            catch
            {
                // Always allow Outlook to close cleanly
            }
        }
    }
}
