using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace DragNGoHelper
{
    /// <summary>
    /// Sleek, always-on-top, Per-Monitor HiDPI-aware Drag Window anchored bottom-right above the clock.
    /// - Dragging the dashed surface initiates a native Windows CF_HDROP multi-file drag into
    ///   Firefox, Chrome, Edge, or any app, then auto-hides on successful drop.
    /// - Auto-closes when the user clicks back inside Outlook (Classic, New, or Outlook on the Web
    ///   in Firefox/Chrome/Edge), while staying open when clicking other browser tabs or the tab strip.
    /// - Also auto-closes after 2 minutes of inactivity.
    /// </summary>
    internal sealed class DragPillForm : Form
    {
        private delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRoundRectRgn(int nLeftRect, int nTopRect, int nRightRect, int nBottomRect, int nWidthEllipse, int nHeightEllipse);

        [DllImport("user32.dll")]
        private static extern int SetWindowRgn(IntPtr hWnd, IntPtr hRgn, bool bRedraw);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(POINT pt);

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HT_CAPTION = 0x2;
        private const int CS_DROPSHADOW = 0x00020000;
        private const int WH_MOUSE_LL = 14;
        private const int WM_LBUTTONDOWN = 0x0201;
        private const uint GA_ROOT = 2;
        private const int IdleAutoCloseMs = 120000; // 2 minutes

        private string _subject = string.Empty;
        private string _sessionDir = string.Empty;
        private string[] _filePaths = new string[0];
        private float _dpiScale = 1.0f;

        private readonly Bitmap _logoBitmap;
        private readonly Panel _headerPanel;
        private readonly Label _lblSubject;
        private readonly Button _btnSettings;
        private readonly Button _btnExplorer;
        private readonly Button _btnClose;
        private readonly Panel _dragArea;
        private readonly Timer _idleTimer;
        private readonly Action _onOpenSettings;

        private LowLevelMouseProc _mouseHookDelegate;
        private IntPtr _mouseHookHandle = IntPtr.Zero;
        private DateTime _shownUtc = DateTime.MinValue;

        private bool _mouseDownOnDrag;
        private Point _dragStartPoint;
        private bool _isHoverDrag;
        private bool _isDragging;

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= CS_DROPSHADOW;
                return cp;
            }
        }

        public DragPillForm(Action onOpenSettings)
        {
            _onOpenSettings = onOpenSettings;
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            TopMost = true;
            ShowInTaskbar = false;
            DoubleBuffered = true;
            BackColor = Color.White;
            Text = "Drag-N-Go Drag Window";
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);

            _dpiScale = DetectDpiScale();
            ClientSize = new Size(S(336), S(114));
            _logoBitmap = HelperIconRenderer.RenderLogoBitmap(S(24));

            // Top header bar (draggable to reposition + Open Folder + Close)
            _headerPanel = new Panel();
            _headerPanel.Location = new Point(1, 1);
            _headerPanel.Size = new Size(ClientSize.Width - 2, S(34));
            _headerPanel.BackColor = Color.FromArgb(248, 250, 252);
            _headerPanel.Cursor = Cursors.SizeAll;
            _headerPanel.MouseDown += OnHeaderMouseDown;

            PictureBox picLogo = new PictureBox();
            picLogo.Image = _logoBitmap;
            picLogo.SizeMode = PictureBoxSizeMode.Zoom;
            picLogo.Size = new Size(S(20), S(20));
            picLogo.Location = new Point(S(10), S(7));
            picLogo.BackColor = Color.Transparent;
            picLogo.MouseDown += OnHeaderMouseDown;
            _headerPanel.Controls.Add(picLogo);

            _btnClose = new Button();
            _btnClose.Text = "\u00D7";
            _btnClose.Font = new Font("Segoe UI", 12f, FontStyle.Regular);
            _btnClose.FlatStyle = FlatStyle.Flat;
            _btnClose.FlatAppearance.BorderSize = 0;
            _btnClose.FlatAppearance.MouseOverBackColor = Color.FromArgb(232, 17, 35);
            _btnClose.BackColor = Color.Transparent;
            _btnClose.ForeColor = Color.FromArgb(95, 105, 118);
            _btnClose.Size = new Size(S(28), S(28));
            _btnClose.Location = new Point(_headerPanel.Width - S(32), S(3));
            _btnClose.Cursor = Cursors.Hand;
            _btnClose.TabStop = false;
            _btnClose.MouseEnter += delegate { _btnClose.ForeColor = Color.White; };
            _btnClose.MouseLeave += delegate { _btnClose.ForeColor = Color.FromArgb(95, 105, 118); };
            _btnClose.Click += delegate { HideDragWindow(); };
            _headerPanel.Controls.Add(_btnClose);

            _btnExplorer = new Button();
            _btnExplorer.Text = "Open Folder";
            _btnExplorer.Font = new Font("Segoe UI", 8.0f, FontStyle.Bold);
            _btnExplorer.FlatStyle = FlatStyle.Flat;
            _btnExplorer.FlatAppearance.BorderSize = 1;
            _btnExplorer.FlatAppearance.BorderColor = Color.FromArgb(209, 217, 226);
            _btnExplorer.FlatAppearance.MouseOverBackColor = Color.FromArgb(234, 241, 249);
            _btnExplorer.BackColor = Color.White;
            _btnExplorer.ForeColor = Color.FromArgb(45, 55, 68);
            _btnExplorer.Size = new Size(S(78), S(24));
            _btnExplorer.Location = new Point(_btnClose.Left - S(82), S(5));
            _btnExplorer.Cursor = Cursors.Hand;
            _btnExplorer.TabStop = false;
            _btnExplorer.Click += delegate { OpenSessionInExplorer(); };
            _headerPanel.Controls.Add(_btnExplorer);

            _btnSettings = new Button();
            _btnSettings.Text = "\u2699";
            _btnSettings.Font = new Font("Segoe UI Symbol", 10.5f, FontStyle.Regular);
            _btnSettings.FlatStyle = FlatStyle.Flat;
            _btnSettings.FlatAppearance.BorderSize = 0;
            _btnSettings.FlatAppearance.MouseOverBackColor = Color.FromArgb(230, 236, 243);
            _btnSettings.BackColor = Color.Transparent;
            _btnSettings.ForeColor = Color.FromArgb(72, 82, 94);
            _btnSettings.Size = new Size(S(26), S(26));
            _btnSettings.Location = new Point(_btnExplorer.Left - S(30), S(4));
            _btnSettings.Cursor = Cursors.Hand;
            _btnSettings.TabStop = false;
            _btnSettings.Click += delegate
            {
                RestartIdleTimer();
                if (_onOpenSettings != null) _onOpenSettings();
            };
            _headerPanel.Controls.Add(_btnSettings);

            _lblSubject = new Label();
            _lblSubject.Location = new Point(S(36), S(8));
            _lblSubject.Size = new Size(_btnSettings.Left - S(40), S(19));
            _lblSubject.Font = new Font("Segoe UI", 9.0f, FontStyle.Bold);
            _lblSubject.ForeColor = Color.FromArgb(27, 31, 35);
            _lblSubject.AutoEllipsis = true;
            _lblSubject.BackColor = Color.Transparent;
            _lblSubject.MouseDown += OnHeaderMouseDown;
            _headerPanel.Controls.Add(_lblSubject);

            Controls.Add(_headerPanel);

            // Main interactive Drag-Out surface (native Windows CF_HDROP for Firefox, Chrome, Edge, etc.)
            _dragArea = new Panel();
            _dragArea.Location = new Point(S(10), S(42));
            _dragArea.Size = new Size(ClientSize.Width - S(20), S(64));
            _dragArea.BackColor = Color.White;
            _dragArea.Cursor = Cursors.Hand;
            _dragArea.Paint += OnDragAreaPaint;
            _dragArea.MouseEnter += delegate { _isHoverDrag = true; _dragArea.Invalidate(); };
            _dragArea.MouseLeave += delegate { _isHoverDrag = false; _dragArea.Invalidate(); };
            _dragArea.MouseDown += OnDragAreaMouseDown;
            _dragArea.MouseMove += OnDragAreaMouseMove;
            _dragArea.MouseUp += OnDragAreaMouseUp;

            Controls.Add(_dragArea);

            _idleTimer = new Timer();
            _idleTimer.Interval = IdleAutoCloseMs;
            _idleTimer.Tick += delegate
            {
                if (!_isDragging && Visible)
                {
                    HideDragWindow();
                }
            };

            _mouseHookDelegate = MouseHookCallback;

            Paint += OnFormPaint;
            KeyPreview = true;
            KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Escape)
                {
                    HideDragWindow();
                }
            };

            ApplyRoundedRegion();
        }

        private float DetectDpiScale()
        {
            try
            {
                IntPtr h = Handle;
                if (h != IntPtr.Zero)
                {
                    uint winDpi = GetDpiForWindow(h);
                    if (winDpi >= 96) return winDpi / 96f;
                }
            }
            catch { }

            try
            {
                using (Graphics g = CreateGraphics())
                {
                    if (g.DpiX >= 96f) return g.DpiX / 96f;
                }
            }
            catch { }
            return 1.0f;
        }

        private int S(int px96)
        {
            return (int)Math.Round(px96 * _dpiScale);
        }

        private void ApplyRoundedRegion()
        {
            try
            {
                int r = S(14);
                IntPtr rgn = CreateRoundRectRgn(0, 0, Width + 1, Height + 1, r, r);
                if (rgn != IntPtr.Zero)
                {
                    SetWindowRgn(Handle, rgn, true);
                }
            }
            catch { }
        }

        public void ShowBatch(string subject, string sessionDir, string[] filePaths, bool repositionToCorner)
        {
            _subject = string.IsNullOrEmpty(subject) ? "Drag-N-Go" : subject;
            _sessionDir = sessionDir ?? string.Empty;
            _filePaths = filePaths ?? new string[0];
            _isDragging = false;
            _mouseDownOnDrag = false;
            _shownUtc = DateTime.UtcNow;

            _lblSubject.Text = _subject;

            if (repositionToCorner || !Visible)
            {
                PositionBottomRightAboveClock();
            }

            _dragArea.Invalidate();
            Invalidate();

            if (!Visible)
            {
                Show();
            }
            BringToFront();

            InstallMouseClickWatcher();
            RestartIdleTimer();
        }

        public void HideDragWindow()
        {
            _idleTimer.Stop();
            UninstallMouseClickWatcher();
            if (Visible)
            {
                Hide();
            }
        }

        private void RestartIdleTimer()
        {
            _idleTimer.Stop();
            _idleTimer.Interval = IdleAutoCloseMs;
            _idleTimer.Start();
        }

        private void InstallMouseClickWatcher()
        {
            if (_mouseHookHandle != IntPtr.Zero) return;
            try
            {
                using (Process curProcess = Process.GetCurrentProcess())
                using (ProcessModule curModule = curProcess.MainModule)
                {
                    IntPtr hMod = curModule != null ? GetModuleHandle(curModule.ModuleName) : IntPtr.Zero;
                    _mouseHookHandle = SetWindowsHookEx(WH_MOUSE_LL, _mouseHookDelegate, hMod, 0);
                }
            }
            catch
            {
                _mouseHookHandle = IntPtr.Zero;
            }
        }

        private void UninstallMouseClickWatcher()
        {
            if (_mouseHookHandle != IntPtr.Zero)
            {
                try { UnhookWindowsHookEx(_mouseHookHandle); } catch { }
                _mouseHookHandle = IntPtr.Zero;
            }
        }

        private IntPtr MouseHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && wParam == (IntPtr)WM_LBUTTONDOWN && Visible && !_isDragging)
                {
                    // Brief grace window right after spawning so a stray click doesn't instantly dismiss it
                    if ((DateTime.UtcNow - _shownUtc).TotalMilliseconds > 650)
                    {
                        MSLLHOOKSTRUCT hookInfo = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(MSLLHOOKSTRUCT));
                        POINT clickPt = hookInfo.pt;

                        if (!Bounds.Contains(clickPt.X, clickPt.Y) && IsClickInsideOutlookContent(clickPt))
                        {
                            BeginInvoke(new Action(HideDragWindow));
                        }
                    }
                }
            }
            catch { }

            return CallNextHookEx(_mouseHookHandle, nCode, wParam, lParam);
        }

        /// <summary>
        /// Returns true when the user clicks back inside Classic Outlook, New Outlook,
        /// or an Outlook on the Web tab (in Firefox, Chrome, or Edge) — while returning false
        /// for other browser tabs (e.g. your target upload website) and the browser tab strip.
        /// </summary>
        private bool IsClickInsideOutlookContent(POINT pt)
        {
            try
            {
                IntPtr hwnd = WindowFromPoint(pt);
                if (hwnd == IntPtr.Zero) return false;

                IntPtr root = GetAncestor(hwnd, GA_ROOT);
                if (root == IntPtr.Zero) root = hwnd;
                if (root == Handle) return false;

                uint pid;
                GetWindowThreadProcessId(root, out pid);
                if (pid == 0) return false;

                string procName = string.Empty;
                using (Process p = Process.GetProcessById((int)pid))
                {
                    procName = (p.ProcessName ?? string.Empty).ToLowerInvariant();
                }

                // Desktop Classic Outlook or New Outlook -> clicking inside closes the Drag Window
                if (procName == "olk" || procName == "outlook")
                {
                    return true;
                }

                // Outlook on the Web in Firefox, Chrome, Edge, or Brave
                if (procName == "firefox" || procName == "chrome" || procName == "msedge" || procName == "brave")
                {
                    RECT winRect;
                    if (GetWindowRect(root, out winRect))
                    {
                        // Ignore clicks in the top tab bar / address strip so switching from Outlook Web
                        // to your target upload tab keeps the Drag Window open!
                        if (pt.Y <= winRect.Top + S(52))
                        {
                            return false;
                        }
                    }

                    StringBuilder titleBuf = new StringBuilder(512);
                    GetWindowText(root, titleBuf, titleBuf.Capacity);
                    string title = titleBuf.ToString();
                    if (title.IndexOf("- Outlook", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        title.IndexOf("Outlook - ", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return true;
                    }
                }
            }
            catch { }

            return false;
        }

        private void PositionBottomRightAboveClock()
        {
            Screen scr = Screen.PrimaryScreen;
            Rectangle work = scr.WorkingArea;

            int x = work.Right - Width - S(14);
            int y = work.Bottom - Height - S(14);

            if (x < work.Left + S(8)) x = work.Left + S(8);
            if (y < work.Top + S(8)) y = work.Top + S(8);

            Location = new Point(x, y);
        }

        public void OpenSessionInExplorer()
        {
            try
            {
                if (!string.IsNullOrEmpty(_sessionDir) && Directory.Exists(_sessionDir))
                {
                    Process.Start("explorer.exe", "\"" + _sessionDir + "\"");
                }
            }
            catch { }
        }

        private void OnHeaderMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                RestartIdleTimer();
                ReleaseCapture();
                SendMessage(Handle, WM_NCLBUTTONDOWN, HT_CAPTION, 0);
            }
        }

        private void OnDragAreaMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && _filePaths.Length > 0)
            {
                RestartIdleTimer();
                _mouseDownOnDrag = true;
                _dragStartPoint = e.Location;
            }
        }

        private void OnDragAreaMouseMove(object sender, MouseEventArgs e)
        {
            if (!_mouseDownOnDrag || _isDragging) return;
            if ((e.Button & MouseButtons.Left) == 0)
            {
                _mouseDownOnDrag = false;
                return;
            }

            int dx = Math.Abs(e.X - _dragStartPoint.X);
            int dy = Math.Abs(e.Y - _dragStartPoint.Y);
            if (dx >= 4 || dy >= 4)
            {
                _mouseDownOnDrag = false;
                BeginNativeFileDropDrag();
            }
        }

        private void OnDragAreaMouseUp(object sender, MouseEventArgs e)
        {
            _mouseDownOnDrag = false;
        }

        private void BeginNativeFileDropDrag()
        {
            List<string> existing = new List<string>();
            for (int i = 0; i < _filePaths.Length; i++)
            {
                if (File.Exists(_filePaths[i]))
                {
                    existing.Add(_filePaths[i]);
                }
            }
            if (existing.Count == 0) return;

            _isDragging = true;
            _idleTimer.Stop();
            _dragArea.Invalidate();

            try
            {
                DataObject data = new DataObject();
                data.SetData(DataFormats.FileDrop, existing.ToArray());

                // Initiate genuine Windows OS CF_HDROP multi-file drag into Firefox / Chrome / Edge / any app!
                DragDropEffects effect = DoDragDrop(data, DragDropEffects.Copy);

                if (effect != DragDropEffects.None)
                {
                    HideDragWindow();
                }
                else
                {
                    RestartIdleTimer();
                }
            }
            catch
            {
                RestartIdleTimer();
            }
            finally
            {
                _isDragging = false;
                _dragArea.Invalidate();
            }
        }

        private void OnFormPaint(object sender, PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (Pen borderPen = new Pen(Color.FromArgb(0, 120, 212), 1.5f))
            {
                e.Graphics.DrawRectangle(borderPen, 0, 0, Width - 1, Height - 1);
            }
            using (Pen dividerPen = new Pen(Color.FromArgb(224, 230, 238), 1f))
            {
                e.Graphics.DrawLine(dividerPen, 1, _headerPanel.Bottom, Width - 2, _headerPanel.Bottom);
            }
        }

        private void OnDragAreaPaint(object sender, PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;

            Rectangle rect = new Rectangle(1, 1, _dragArea.Width - 3, _dragArea.Height - 3);
            Color fillColor = _isDragging
                ? Color.FromArgb(209, 232, 252)
                : (_isHoverDrag ? Color.FromArgb(225, 240, 253) : Color.FromArgb(239, 246, 252));
            Color borderColor = _isHoverDrag || _isDragging
                ? Color.FromArgb(0, 103, 184)
                : Color.FromArgb(0, 120, 212);

            using (GraphicsPath path = HelperIconRenderer.CreateRoundedRectPath(rect.X, rect.Y, rect.Width, rect.Height, S(8)))
            using (SolidBrush fill = new SolidBrush(fillColor))
            using (Pen pen = new Pen(borderColor, _isHoverDrag ? 2.0f : 1.5f))
            {
                pen.DashStyle = _isDragging ? DashStyle.Solid : DashStyle.Dash;
                g.FillPath(fill, path);
                g.DrawPath(pen, path);
            }

            // Grip dots on the left
            using (SolidBrush dotBrush = new SolidBrush(Color.FromArgb(0, 120, 212)))
            {
                int gx = S(14);
                int gyStart = S(20);
                int step = S(9);
                int r = Math.Max(2, S(2));
                for (int row = 0; row < 3; row++)
                {
                    g.FillEllipse(dotBrush, gx, gyStart + row * step, r * 2, r * 2);
                    g.FillEllipse(dotBrush, gx + S(7), gyStart + row * step, r * 2, r * 2);
                }
            }

            int count = _filePaths.Length;
            string headline = _isDragging
                ? "Drop files into your browser..."
                : string.Format("Drag {0} {1} into your browser  \u2196", count, count == 1 ? "file" : "files");

            string preview = BuildFilePreviewText();

            int textX = S(34);
            int textW = _dragArea.Width - textX - S(12);

            using (Font fTitle = new Font("Segoe UI", 9.6f, FontStyle.Bold))
            using (Font fSub = new Font("Segoe UI", 8.2f, FontStyle.Regular))
            using (SolidBrush bTitle = new SolidBrush(Color.FromArgb(0, 90, 158)))
            using (SolidBrush bSub = new SolidBrush(Color.FromArgb(82, 92, 104)))
            {
                StringFormat sf = new StringFormat();
                sf.Trimming = StringTrimming.EllipsisCharacter;
                sf.FormatFlags = StringFormatFlags.NoWrap;

                g.DrawString(headline, fTitle, bTitle, new RectangleF(textX, S(11), textW, S(22)), sf);
                g.DrawString(preview, fSub, bSub, new RectangleF(textX, S(35), textW, S(18)), sf);
            }
        }

        private string BuildFilePreviewText()
        {
            if (_filePaths.Length == 0) return "No files ready";
            if (_filePaths.Length == 1) return Path.GetFileName(_filePaths[0]);
            if (_filePaths.Length == 2)
            {
                return Path.GetFileName(_filePaths[0]) + ", " + Path.GetFileName(_filePaths[1]);
            }
            return string.Format("{0}, +{1} more", Path.GetFileName(_filePaths[0]), _filePaths.Length - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                UninstallMouseClickWatcher();
                if (_idleTimer != null) _idleTimer.Dispose();
                if (_logoBitmap != null) _logoBitmap.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
