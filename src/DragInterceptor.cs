using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Detects when the user starts dragging an email or attachment inside Classic Outlook
    /// and drags the pointer outside the Outlook window. Cancels Outlook's proprietary
    /// virtual-stream OLE drag and seamlessly hands off a standard Windows CF_HDROP
    /// (DataFormats.FileDrop) drag event pointing to the exported local %TEMP% files so
    /// Chrome, Edge, Firefox, and web apps accept the drop directly.
    /// </summary>
    internal sealed class DragInterceptor : IDisposable
    {
        private const int TitleBarIgnoreHeightPx = 36;
        private const int ResizeBorderIgnorePx = 6;

        private readonly Control _staHost;
        private readonly OutlookItemExporter _exporter;
        private readonly TempFileManager _tempManager;
        private readonly uint _outlookPid;

        // Keep delegate alive in a field so GC never collects it while hooked!
        private NativeMethods.LowLevelMouseProc _hookProc;
        private IntPtr _hookHandle = IntPtr.Zero;

        private bool _mouseDownInOutlook;
        private bool _dragDispatched;
        private bool _isInOurDragDrop;
        private volatile bool _isPaused;
        private IntPtr _downRootHwnd = IntPtr.Zero;
        private NativeMethods.RECT _downRootRect;
        private NativeMethods.POINT _downPoint;
        private string _downChildClass = string.Empty;
        private bool _disposed;

        public bool IsPaused
        {
            get { return _isPaused; }
            set
            {
                _isPaused = value;
                if (value)
                {
                    ResetTrackingState();
                }
                _tempManager.Log(value ? "Drag-N-Go paused by user." : "Drag-N-Go resumed by user.");
            }
        }

        public DragInterceptor(Control staHost, OutlookItemExporter exporter, TempFileManager tempManager)
        {
            _staHost = staHost;
            _exporter = exporter;
            _tempManager = tempManager;
            _outlookPid = (uint)Process.GetCurrentProcess().Id;
        }

        public void Start()
        {
            if (_hookHandle != IntPtr.Zero) return;

            _hookProc = MouseHookCallback;
            using (Process curProc = Process.GetCurrentProcess())
            using (ProcessModule curModule = curProc.MainModule)
            {
                IntPtr hMod = NativeMethods.GetModuleHandle(curModule != null ? curModule.ModuleName : null);
                _hookHandle = NativeMethods.SetWindowsHookEx(NativeMethods.WH_MOUSE_LL, _hookProc, hMod, 0);
            }

            if (_hookHandle != IntPtr.Zero)
            {
                _tempManager.Log("WH_MOUSE_LL drag interceptor installed.");
            }
            else
            {
                _tempManager.Log("Failed to install WH_MOUSE_LL drag interceptor.");
            }
        }

        private IntPtr MouseHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && !_isInOurDragDrop && !_isPaused)
            {
                int msg = wParam.ToInt32();
                if (msg == NativeMethods.WM_LBUTTONDOWN ||
                    msg == NativeMethods.WM_MOUSEMOVE ||
                    msg == NativeMethods.WM_LBUTTONUP)
                {
                    try
                    {
                        NativeMethods.MSLLHOOKSTRUCT hookStruct =
                            (NativeMethods.MSLLHOOKSTRUCT)System.Runtime.InteropServices.Marshal.PtrToStructure(
                                lParam, typeof(NativeMethods.MSLLHOOKSTRUCT));

                        if (msg == NativeMethods.WM_LBUTTONDOWN)
                        {
                            HandleHookMouseDown(hookStruct.pt);
                        }
                        else if (msg == NativeMethods.WM_MOUSEMOVE)
                        {
                            HandleHookMouseMove(hookStruct.pt);
                        }
                        else if (msg == NativeMethods.WM_LBUTTONUP)
                        {
                            ResetTrackingState();
                        }
                    }
                    catch
                    {
                        // Never allow an exception to escape a Win32 hook callback
                    }
                }
            }

            return NativeMethods.CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        private void HandleHookMouseDown(NativeMethods.POINT pt)
        {
            ResetTrackingState();

            IntPtr childHwnd = NativeMethods.WindowFromPoint(pt);
            if (childHwnd == IntPtr.Zero) return;

            IntPtr rootHwnd = NativeMethods.GetAncestor(childHwnd, NativeMethods.GA_ROOT);
            if (rootHwnd == IntPtr.Zero) return;

            uint pid = NativeMethods.GetProcessIdForWindow(rootHwnd);
            if (pid != _outlookPid) return;

            NativeMethods.RECT rect;
            if (!NativeMethods.GetWindowRect(rootHwnd, out rect)) return;

            // Ignore clicks in the window title bar or resize edges so moving/resizing Outlook is unaffected
            if (pt.Y < rect.Top + TitleBarIgnoreHeightPx) return;
            if (pt.X < rect.Left + ResizeBorderIgnorePx ||
                pt.X > rect.Right - ResizeBorderIgnorePx ||
                pt.Y > rect.Bottom - ResizeBorderIgnorePx)
            {
                return;
            }

            string childClass = NativeMethods.GetWindowClassName(childHwnd);
            if (string.Equals(childClass, "ScrollBar", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            _mouseDownInOutlook = true;
            _downRootHwnd = rootHwnd;
            _downRootRect = rect;
            _downPoint = pt;
            _downChildClass = childClass;
        }

        private void HandleHookMouseMove(NativeMethods.POINT pt)
        {
            if (!_mouseDownInOutlook || _dragDispatched) return;

            int dx = Math.Abs(pt.X - _downPoint.X);
            int dy = Math.Abs(pt.Y - _downPoint.Y);
            if (dx < SystemInformation.DragSize.Width && dy < SystemInformation.DragSize.Height)
            {
                return;
            }

            IntPtr targetHwnd = NativeMethods.WindowFromPoint(pt);
            IntPtr targetRoot = targetHwnd != IntPtr.Zero
                ? NativeMethods.GetAncestor(targetHwnd, NativeMethods.GA_ROOT)
                : IntPtr.Zero;
            uint targetPid = NativeMethods.GetProcessIdForWindow(targetRoot);

            // Still inside Outlook — let Outlook handle internal folder moves normally
            if (targetPid == _outlookPid) return;

            // Verify Outlook's window itself didn't move (rules out window dragging)
            NativeMethods.RECT currentRect;
            if (NativeMethods.GetWindowRect(_downRootHwnd, out currentRect))
            {
                if (currentRect.Left != _downRootRect.Left ||
                    currentRect.Top != _downRootRect.Top ||
                    currentRect.Right != _downRootRect.Right ||
                    currentRect.Bottom != _downRootRect.Bottom)
                {
                    ResetTrackingState();
                    return;
                }
            }

            // Mouse started in Outlook and has now crossed out into another app (browser, desktop, etc.)!
            _dragDispatched = true;
            string capturedClass = _downChildClass;

            if (_staHost != null && _staHost.IsHandleCreated && !_staHost.IsDisposed)
            {
                _staHost.BeginInvoke(new Action(delegate
                {
                    BeginExternalDragHandoff(capturedClass);
                }));
            }
        }

        private void BeginExternalDragHandoff(string downChildClass)
        {
            if (_disposed || _isInOurDragDrop) return;

            try
            {
                if (!NativeMethods.IsLeftMouseButtonDown())
                {
                    ResetTrackingState();
                    return;
                }

                // Confirm an email or attachment is actually selected before cancelling anything
                if (!_exporter.HasDraggableSelection(downChildClass))
                {
                    ResetTrackingState();
                    return;
                }

                _tempManager.Log("External drag detected (control class: " + downChildClass + "). Cancelling Outlook OLE drag...");

                // Step 1: Cancel Outlook's proprietary virtual-stream drag cleanly without releasing mouse button
                NativeMethods.SendEscapeKeyToCancelOutlookDrag();

                // Step 2: Allow Outlook's nested OLE DoDragDrop modal loop ~40ms to unwind on the STA thread,
                // then export the temp files and launch a standard CF_HDROP Windows drag event.
                Timer handoffTimer = new Timer();
                handoffTimer.Interval = 40;
                handoffTimer.Tick += delegate
                {
                    handoffTimer.Stop();
                    handoffTimer.Dispose();
                    ExecuteFileDropDrag(downChildClass);
                };
                handoffTimer.Start();
            }
            catch (Exception ex)
            {
                _tempManager.Log("BeginExternalDragHandoff error: " + ex.Message);
                ResetTrackingState();
            }
        }

        private void ExecuteFileDropDrag(string downChildClass)
        {
            if (_disposed || _isInOurDragDrop) return;

            try
            {
                if (!NativeMethods.IsLeftMouseButtonDown())
                {
                    ResetTrackingState();
                    return;
                }

                string[] filePaths = _exporter.ExportCurrentDragSelection(downChildClass);
                if (filePaths == null || filePaths.Length == 0)
                {
                    ResetTrackingState();
                    return;
                }

                if (!NativeMethods.IsLeftMouseButtonDown())
                {
                    _tempManager.Log("Mouse released before export completed; skipping DoDragDrop.");
                    ResetTrackingState();
                    return;
                }

                DataObject dataObject = new DataObject();
                dataObject.SetData(DataFormats.FileDrop, filePaths);

                // Signal DROPEFFECT_COPY so browsers and OS targets copy rather than move our temp files
                byte[] copyEffect = BitConverter.GetBytes((int)DragDropEffects.Copy);
                MemoryStream effectStream = new MemoryStream(copyEffect);
                dataObject.SetData("Preferred DropEffect", effectStream);

                _isInOurDragDrop = true;
                try
                {
                    _tempManager.Log(string.Format("Starting CF_HDROP DoDragDrop with {0} file(s).", filePaths.Length));
                    _staHost.DoDragDrop(dataObject, DragDropEffects.Copy);
                }
                finally
                {
                    _isInOurDragDrop = false;
                    ResetTrackingState();
                    try { effectStream.Dispose(); } catch { }
                }
            }
            catch (Exception ex)
            {
                _isInOurDragDrop = false;
                ResetTrackingState();
                _tempManager.Log("ExecuteFileDropDrag error: " + ex.Message);
            }
        }

        private void ResetTrackingState()
        {
            _mouseDownInOutlook = false;
            _dragDispatched = false;
            _downRootHwnd = IntPtr.Zero;
            _downChildClass = string.Empty;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;

            if (_hookHandle != IntPtr.Zero)
            {
                try { NativeMethods.UnhookWindowsHookEx(_hookHandle); } catch { }
                _hookHandle = IntPtr.Zero;
            }
            _hookProc = null;
        }
    }
}
