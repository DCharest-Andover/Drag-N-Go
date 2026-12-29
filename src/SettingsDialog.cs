using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Spacious, Per-Monitor HiDPI-safe tabbed Settings window opened from the icon-only Settings gear button.
    /// Tabs:
    ///   1. Settings  — Convert attached .msg files to PDF + local storage & cleanup summary
    ///   2. About     — Version, Developer (Dave Charest), GitHub link, and Check for Updates
    ///   3. Changelog — Clean, readable formatted release history (v1.0 + Beta 0.x history)
    /// </summary>
    internal sealed class SettingsDialog : Form
    {
        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        private readonly AddinConfig _config;
        private readonly TempFileManager _tempManager;
        private readonly bool _isActive;
        private readonly Action _requestOutlookQuit;
        private readonly Bitmap _logoBitmap;
        private readonly float _dpiScale;

        private CheckBox _chkConvertMsg;
        private CheckBox _chkConvertWord;
        private CheckBox _chkConvertExcel;
        private CheckBox _chkConvertImages;
        private Button _btnCheckUpdates;
        private Button _btnInstallUpdate;
        private Label _lblUpdateStatus;
        private LinkLabel _lnkReleasePage;
        private UpdateCheckResult _latestUpdateResult;

        public SettingsDialog(AddinConfig config, TempFileManager tempManager, bool isActive, Action requestOutlookQuit)
        {
            _config = config ?? new AddinConfig();
            _tempManager = tempManager;
            _isActive = isActive;
            _requestOutlookQuit = requestOutlookQuit;

            // Measure live monitor DPI (Outlook is Per-Monitor DPI Aware, often 150%-200% on HiDPI screens)
            _dpiScale = DetectCurrentDpiScale();

            AutoScaleMode = AutoScaleMode.None;
            Text = VersionInfo.ProductName + " Settings";
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            BackColor = Color.FromArgb(245, 246, 248);
            ClientSize = new Size(S(620), S(565));
            MinimumSize = new Size(S(560), S(480));

            _logoBitmap = RibbonIconRenderer.RenderMailOutTopLeftBitmap(S(64), _isActive);

            // Bottom footer bar with Dock + FlowLayoutPanel so Close is always visible at any DPI
            Panel footerPanel = new Panel();
            footerPanel.Dock = DockStyle.Bottom;
            footerPanel.Height = S(56);
            footerPanel.BackColor = Color.FromArgb(245, 246, 248);

            Panel footerBorder = new Panel();
            footerBorder.Dock = DockStyle.Top;
            footerBorder.Height = 1;
            footerBorder.BackColor = Color.FromArgb(221, 225, 230);
            footerPanel.Controls.Add(footerBorder);

            FlowLayoutPanel footerButtons = new FlowLayoutPanel();
            footerButtons.Dock = DockStyle.Fill;
            footerButtons.FlowDirection = FlowDirection.RightToLeft;
            footerButtons.WrapContents = false;
            footerButtons.Padding = new Padding(S(16), S(11), S(16), S(11));

            Button btnClose = new Button();
            btnClose.Text = "Close";
            btnClose.Size = new Size(S(96), S(32));
            btnClose.BackColor = Color.FromArgb(0, 120, 212);
            btnClose.ForeColor = Color.White;
            btnClose.FlatStyle = FlatStyle.Flat;
            btnClose.FlatAppearance.BorderSize = 0;
            btnClose.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            btnClose.Margin = new Padding(0);
            btnClose.Click += delegate { Close(); };
            footerButtons.Controls.Add(btnClose);
            footerPanel.Controls.Add(footerButtons);

            // Main tabbed content host
            Panel contentHost = new Panel();
            contentHost.Dock = DockStyle.Fill;
            contentHost.Padding = new Padding(S(14), S(12), S(14), S(8));

            TabControl tabs = new TabControl();
            tabs.Dock = DockStyle.Fill;
            tabs.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            tabs.Padding = new Point(S(14), S(6));

            tabs.TabPages.Add(BuildSettingsTab());
            tabs.TabPages.Add(BuildAboutTab());
            tabs.TabPages.Add(BuildChangelogTab());

            contentHost.Controls.Add(tabs);
            Controls.Add(contentHost);
            Controls.Add(footerPanel);

            AcceptButton = btnClose;
            CancelButton = btnClose;
        }

        private float DetectCurrentDpiScale()
        {
            try
            {
                // Ensure handle exists so GetDpiForWindow reads the exact monitor DPI
                IntPtr h = Handle;
                if (h != IntPtr.Zero)
                {
                    uint winDpi = GetDpiForWindow(h);
                    if (winDpi >= 96)
                    {
                        return winDpi / 96f;
                    }
                }
            }
            catch
            {
                // Older Windows fallback
            }

            try
            {
                using (Graphics g = CreateGraphics())
                {
                    if (g.DpiX >= 96f)
                    {
                        return g.DpiX / 96f;
                    }
                }
            }
            catch { }

            return 1.0f;
        }

        private int S(int px96)
        {
            return (int)Math.Round(px96 * _dpiScale);
        }

        private TabPage BuildSettingsTab()
        {
            TabPage page = new TabPage("Settings");
            page.BackColor = Color.White;
            page.AutoScroll = true;
            page.Padding = new Padding(S(20), S(18), S(20), S(18));

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Top;
            layout.AutoSize = true;
            layout.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            layout.ColumnCount = 1;
            layout.RowCount = 9;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblExportHeading = new Label();
            lblExportHeading.Text = "Export Options";
            lblExportHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblExportHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblExportHeading.AutoSize = true;
            lblExportHeading.Margin = new Padding(0, 0, 0, S(10));
            layout.Controls.Add(lblExportHeading, 0, 0);

            _chkConvertMsg = CreateExportOptionCheckBox(
                "Convert attached .msg emails to PDF (and extract inner attachments)",
                _config.ConvertAttachedMsgToPdf,
                !_config.IsConvertAttachedMsgPolicyLocked);
            _chkConvertMsg.CheckedChanged += delegate
            {
                _config.SaveConvertAttachedMsgPreference(_chkConvertMsg.Checked);
                if (_tempManager != null)
                {
                    _tempManager.Log("ConvertAttachedMsgToPdf set via Settings to: " + _chkConvertMsg.Checked);
                }
            };
            layout.Controls.Add(_chkConvertMsg, 0, 1);

            _chkConvertWord = CreateExportOptionCheckBox(
                "Convert attached Word docs (.doc, .docx, .rtf) to PDF",
                _config.ConvertAttachedWordToPdf,
                !_config.IsConvertAttachedWordPolicyLocked);
            _chkConvertWord.CheckedChanged += delegate
            {
                _config.SaveConvertAttachedWordPreference(_chkConvertWord.Checked);
                if (_tempManager != null)
                {
                    _tempManager.Log("ConvertAttachedWordToPdf set via Settings to: " + _chkConvertWord.Checked);
                }
            };
            layout.Controls.Add(_chkConvertWord, 0, 2);

            _chkConvertExcel = CreateExportOptionCheckBox(
                "Convert attached Excel docs (.xls, .xlsx, .xlsm, .xlsb, .csv) to PDF",
                _config.ConvertAttachedExcelToPdf,
                !_config.IsConvertAttachedExcelPolicyLocked);
            _chkConvertExcel.CheckedChanged += delegate
            {
                _config.SaveConvertAttachedExcelPreference(_chkConvertExcel.Checked);
                if (_tempManager != null)
                {
                    _tempManager.Log("ConvertAttachedExcelToPdf set via Settings to: " + _chkConvertExcel.Checked);
                }
            };
            layout.Controls.Add(_chkConvertExcel, 0, 3);

            _chkConvertImages = CreateExportOptionCheckBox(
                "Convert attached images (HEIC, JPG, PNG, GIF, TIF, WebP, BMP) to PDF",
                _config.ConvertAttachedImagesToPdf,
                !_config.IsConvertAttachedImagesPolicyLocked);
            _chkConvertImages.CheckedChanged += delegate
            {
                _config.SaveConvertAttachedImagesPreference(_chkConvertImages.Checked);
                if (_tempManager != null)
                {
                    _tempManager.Log("ConvertAttachedImagesToPdf set via Settings to: " + _chkConvertImages.Checked);
                }
            };
            layout.Controls.Add(_chkConvertImages, 0, 4);

            bool anyPolicyLocked = _config.IsConvertAttachedMsgPolicyLocked
                || _config.IsConvertAttachedWordPolicyLocked
                || _config.IsConvertAttachedExcelPolicyLocked
                || _config.IsConvertAttachedImagesPolicyLocked;

            Label lblExportHelp = new Label();
            lblExportHelp.AutoSize = true;
            lblExportHelp.MaximumSize = new Size(S(500), 0);
            lblExportHelp.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            lblExportHelp.ForeColor = Color.FromArgb(95, 105, 118);
            lblExportHelp.Margin = new Padding(S(2), S(6), 0, S(4));
            lblExportHelp.Text = anyPolicyLocked
                ? "Unchecked types keep their original format. If a file cannot be converted, the original attachment is safely included instead. Disabled options are managed by your administrator via Group Policy."
                : "Unchecked types keep their original format. Multi-page TIFFs and iPhone HEIC photos (auto-rotated upright) are supported. If a file is password-protected or cannot be converted, the original attachment is safely included instead.";
            layout.Controls.Add(lblExportHelp, 0, 5);

            layout.Controls.Add(CreateHorizontalDivider(), 0, 6);

            Label lblStorageHeading = new Label();
            lblStorageHeading.Text = "Local Storage & Cleanup";
            lblStorageHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblStorageHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblStorageHeading.AutoSize = true;
            lblStorageHeading.Margin = new Padding(0, S(4), 0, S(10));
            layout.Controls.Add(lblStorageHeading, 0, 7);

            // AutoSize column 0 ensures labels never wrap or get clipped at any DPI
            TableLayoutPanel infoGrid = new TableLayoutPanel();
            infoGrid.Dock = DockStyle.Top;
            infoGrid.AutoSize = true;
            infoGrid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            infoGrid.ColumnCount = 2;
            infoGrid.RowCount = 4;
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            string tempPath = _tempManager != null ? _tempManager.RootTempDir : @"%TEMP%\Drag-N-Go";
            AddKeyValueRow(infoGrid, 0, "Status:", _isActive ? "Active (drag enabled)" : "Paused (click ribbon icon to resume)");
            AddKeyValueRow(infoGrid, 1, "Temp folder:", tempPath);
            AddKeyValueRow(infoGrid, 2, "Auto-cleanup:", string.Format("Every {0} minutes, plus on Outlook start & close", _config.CleanupIntervalMinutes));
            AddKeyValueRow(infoGrid, 3, "Privacy:", "100% local — no email data ever leaves your computer");

            layout.Controls.Add(infoGrid, 0, 8);
            page.Controls.Add(layout);
            return page;
        }

        private CheckBox CreateExportOptionCheckBox(string text, bool isChecked, bool isEnabled)
        {
            CheckBox chk = new CheckBox();
            chk.Text = text;
            chk.Font = new Font("Segoe UI", 9.4f, FontStyle.Regular);
            chk.ForeColor = Color.FromArgb(27, 31, 35);
            chk.AutoSize = true;
            chk.Checked = isChecked;
            chk.Enabled = isEnabled;
            chk.Margin = new Padding(S(2), 0, 0, S(8));
            return chk;
        }

        private TabPage BuildAboutTab()
        {
            TabPage page = new TabPage("About");
            page.BackColor = Color.White;
            page.AutoScroll = true;
            page.Padding = new Padding(S(20), S(18), S(20), S(18));

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Top;
            layout.AutoSize = true;
            layout.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            layout.ColumnCount = 1;
            layout.RowCount = 5;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            // App icon + title header
            TableLayoutPanel headerGrid = new TableLayoutPanel();
            headerGrid.Dock = DockStyle.Top;
            headerGrid.AutoSize = true;
            headerGrid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            headerGrid.ColumnCount = 2;
            headerGrid.RowCount = 1;
            headerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            headerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            PictureBox pic = new PictureBox();
            pic.Size = new Size(S(48), S(48));
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            pic.Image = _logoBitmap;
            pic.Margin = new Padding(0, S(2), S(14), 0);
            headerGrid.Controls.Add(pic, 0, 0);

            FlowLayoutPanel titleStack = new FlowLayoutPanel();
            titleStack.FlowDirection = FlowDirection.TopDown;
            titleStack.AutoSize = true;
            titleStack.WrapContents = false;
            titleStack.Margin = new Padding(0);

            Label lblApp = new Label();
            lblApp.Text = VersionInfo.ProductName;
            lblApp.Font = new Font("Segoe UI", 14f, FontStyle.Bold);
            lblApp.ForeColor = Color.FromArgb(27, 31, 35);
            lblApp.AutoSize = true;
            lblApp.Margin = new Padding(0, 0, 0, S(2));
            titleStack.Controls.Add(lblApp);

            Label lblTagline = new Label();
            lblTagline.Text = "Classic Outlook to Web Browser Drag-and-Drop Add-in";
            lblTagline.Font = new Font("Segoe UI", 9.0f, FontStyle.Regular);
            lblTagline.ForeColor = Color.FromArgb(95, 105, 118);
            lblTagline.AutoSize = true;
            lblTagline.MaximumSize = new Size(S(420), 0);
            lblTagline.Margin = new Padding(0);
            titleStack.Controls.Add(lblTagline);

            headerGrid.Controls.Add(titleStack, 1, 0);
            layout.Controls.Add(headerGrid, 0, 0);

            layout.Controls.Add(CreateHorizontalDivider(), 0, 1);

            // Version / Developer / GitHub rows — AutoSize column 0 so labels never clip!
            TableLayoutPanel metaGrid = new TableLayoutPanel();
            metaGrid.Dock = DockStyle.Top;
            metaGrid.AutoSize = true;
            metaGrid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            metaGrid.ColumnCount = 2;
            metaGrid.RowCount = 3;
            metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            AddKeyValueRow(metaGrid, 0, "Version:", VersionInfo.DisplayVersion);
            AddKeyValueRow(metaGrid, 1, "Developer:", VersionInfo.Developer);

            Label lblRepoKey = new Label();
            lblRepoKey.Text = "GitHub:";
            lblRepoKey.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            lblRepoKey.ForeColor = Color.FromArgb(66, 74, 83);
            lblRepoKey.AutoSize = true;
            lblRepoKey.Margin = new Padding(0, S(4), S(14), S(4));
            metaGrid.Controls.Add(lblRepoKey, 0, 2);

            LinkLabel lnkRepo = new LinkLabel();
            lnkRepo.Text = VersionInfo.RepoUrl;
            lnkRepo.Font = new Font("Segoe UI", 9.0f, FontStyle.Regular);
            lnkRepo.AutoSize = true;
            lnkRepo.LinkColor = Color.FromArgb(0, 120, 212);
            lnkRepo.Margin = new Padding(0, S(4), 0, S(4));
            lnkRepo.LinkClicked += delegate { OpenUrlSafe(VersionInfo.RepoUrl); };
            metaGrid.Controls.Add(lnkRepo, 1, 2);

            layout.Controls.Add(metaGrid, 0, 2);

            layout.Controls.Add(CreateHorizontalDivider(), 0, 3);

            // Updates section
            FlowLayoutPanel updatesPanel = new FlowLayoutPanel();
            updatesPanel.Dock = DockStyle.Top;
            updatesPanel.AutoSize = true;
            updatesPanel.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            updatesPanel.FlowDirection = FlowDirection.TopDown;
            updatesPanel.WrapContents = false;
            updatesPanel.Margin = new Padding(0, S(4), 0, 0);

            Label lblUpdatesHeading = new Label();
            lblUpdatesHeading.Text = "Updates";
            lblUpdatesHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblUpdatesHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblUpdatesHeading.AutoSize = true;
            lblUpdatesHeading.Margin = new Padding(0, 0, 0, S(8));
            updatesPanel.Controls.Add(lblUpdatesHeading);

            FlowLayoutPanel buttonRow = new FlowLayoutPanel();
            buttonRow.FlowDirection = FlowDirection.LeftToRight;
            buttonRow.AutoSize = true;
            buttonRow.WrapContents = false;
            buttonRow.Margin = new Padding(0, 0, 0, S(8));

            _btnCheckUpdates = new Button();
            _btnCheckUpdates.Text = "Check for Updates";
            _btnCheckUpdates.Size = new Size(S(155), S(32));
            _btnCheckUpdates.FlatStyle = FlatStyle.System;
            _btnCheckUpdates.Enabled = !_config.DisableUpdateCheck;
            _btnCheckUpdates.Margin = new Padding(0, 0, S(10), 0);
            _btnCheckUpdates.Click += OnCheckUpdatesClick;
            buttonRow.Controls.Add(_btnCheckUpdates);

            _btnInstallUpdate = new Button();
            _btnInstallUpdate.Text = "Download && Install";
            _btnInstallUpdate.Size = new Size(S(155), S(32));
            _btnInstallUpdate.BackColor = Color.FromArgb(0, 120, 212);
            _btnInstallUpdate.ForeColor = Color.White;
            _btnInstallUpdate.FlatStyle = FlatStyle.Flat;
            _btnInstallUpdate.FlatAppearance.BorderSize = 0;
            _btnInstallUpdate.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            _btnInstallUpdate.Visible = false;
            _btnInstallUpdate.Margin = new Padding(0);
            _btnInstallUpdate.Click += OnInstallUpdateClick;
            buttonRow.Controls.Add(_btnInstallUpdate);

            updatesPanel.Controls.Add(buttonRow);

            _lblUpdateStatus = new Label();
            _lblUpdateStatus.AutoSize = true;
            _lblUpdateStatus.MaximumSize = new Size(S(490), 0);
            _lblUpdateStatus.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            _lblUpdateStatus.ForeColor = Color.FromArgb(95, 105, 118);
            _lblUpdateStatus.Margin = new Padding(0, 0, 0, S(4));
            _lblUpdateStatus.Text = _config.DisableUpdateCheck
                ? "Update checks are disabled by your administrator."
                : "Checks GitHub Releases only when clicked. No email or user data is sent.";
            updatesPanel.Controls.Add(_lblUpdateStatus);

            _lnkReleasePage = new LinkLabel();
            _lnkReleasePage.Text = "Open Releases page in browser";
            _lnkReleasePage.AutoSize = true;
            _lnkReleasePage.LinkColor = Color.FromArgb(0, 120, 212);
            _lnkReleasePage.Visible = false;
            _lnkReleasePage.Margin = new Padding(0);
            _lnkReleasePage.LinkClicked += delegate
            {
                string url = (_latestUpdateResult != null && !string.IsNullOrEmpty(_latestUpdateResult.ReleasePageUrl))
                    ? _latestUpdateResult.ReleasePageUrl
                    : VersionInfo.ReleasesPageUrl;
                OpenUrlSafe(url);
            };
            updatesPanel.Controls.Add(_lnkReleasePage);

            layout.Controls.Add(updatesPanel, 0, 4);
            page.Controls.Add(layout);
            return page;
        }

        private TabPage BuildChangelogTab()
        {
            TabPage page = new TabPage("Changelog");
            page.BackColor = Color.White;
            page.Padding = new Padding(S(16), S(14), S(16), S(14));

            RichTextBox rtb = new RichTextBox();
            rtb.Dock = DockStyle.Fill;
            rtb.ReadOnly = true;
            rtb.BorderStyle = BorderStyle.None;
            rtb.BackColor = Color.White;
            rtb.ForeColor = Color.FromArgb(36, 41, 47);
            rtb.ScrollBars = RichTextBoxScrollBars.Vertical;
            rtb.WordWrap = true;
            rtb.DetectUrls = false;

            Font headerFont = new Font("Segoe UI", 10.2f, FontStyle.Bold);
            Font bodyFont = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            Color headerColor = Color.FromArgb(0, 103, 184);
            Color bodyColor = Color.FromArgb(45, 52, 60);

            VersionInfo.ReleaseEntry[] entries = VersionInfo.GetChangelogEntries();
            for (int i = 0; i < entries.Length; i++)
            {
                if (i > 0)
                {
                    rtb.SelectionFont = bodyFont;
                    rtb.AppendText("\r\n");
                }

                rtb.SelectionFont = headerFont;
                rtb.SelectionColor = headerColor;
                rtb.AppendText(entries[i].VersionTitle + "\r\n");

                for (int b = 0; b < entries[i].Bullets.Length; b++)
                {
                    rtb.SelectionFont = bodyFont;
                    rtb.SelectionColor = bodyColor;
                    rtb.SelectionIndent = S(14);
                    rtb.SelectionHangingIndent = S(10);
                    rtb.AppendText("•  " + entries[i].Bullets[b] + "\r\n");
                }

                rtb.SelectionIndent = 0;
                rtb.SelectionHangingIndent = 0;
            }

            rtb.SelectionStart = 0;
            rtb.SelectionLength = 0;

            page.Controls.Add(rtb);
            return page;
        }

        private void OnCheckUpdatesClick(object sender, EventArgs e)
        {
            _btnCheckUpdates.Enabled = false;
            _btnInstallUpdate.Visible = false;
            _lnkReleasePage.Visible = false;
            _lblUpdateStatus.ForeColor = Color.FromArgb(11, 79, 138);
            _lblUpdateStatus.Text = "Checking GitHub for the latest release...";

            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateCheckResult res = UpdateChecker.CheckForUpdate(VersionInfo.DefaultLatestReleaseApiUrl);
                if (IsDisposed || !IsHandleCreated) return;

                BeginInvoke(new Action(delegate
                {
                    _btnCheckUpdates.Enabled = true;
                    _latestUpdateResult = res;

                    if (!res.Success)
                    {
                        _lblUpdateStatus.ForeColor = Color.FromArgb(164, 38, 44);
                        _lblUpdateStatus.Text = res.ErrorMessage;
                        _lnkReleasePage.Visible = true;
                        return;
                    }

                    if (res.NoReleasesPublishedYet)
                    {
                        _lblUpdateStatus.ForeColor = Color.FromArgb(27, 94, 32);
                        _lblUpdateStatus.Text = "You are running v" + VersionInfo.DisplayVersion + " (no newer release published on GitHub yet).";
                        _lnkReleasePage.Visible = true;
                        return;
                    }

                    if (res.UpdateAvailable)
                    {
                        _lblUpdateStatus.ForeColor = Color.FromArgb(0, 103, 184);
                        _lblUpdateStatus.Text = string.Format(
                            "New version available: v{0} (you have v{1}).",
                            res.LatestVersion,
                            VersionInfo.DisplayVersion);

                        if (!string.IsNullOrEmpty(res.InstallerDownloadUrl))
                        {
                            _btnInstallUpdate.Text = "Install v" + res.LatestVersion;
                            _btnInstallUpdate.Visible = true;
                        }
                        _lnkReleasePage.Visible = true;
                    }
                    else
                    {
                        _lblUpdateStatus.ForeColor = Color.FromArgb(27, 94, 32);
                        _lblUpdateStatus.Text = "You are up to date (v" + VersionInfo.DisplayVersion + ").";
                        _lnkReleasePage.Visible = false;
                    }
                }));
            });
        }

        private void OnInstallUpdateClick(object sender, EventArgs e)
        {
            if (_latestUpdateResult == null || string.IsNullOrEmpty(_latestUpdateResult.InstallerDownloadUrl))
            {
                OpenUrlSafe(VersionInfo.ReleasesPageUrl);
                return;
            }

            string targetVer = !string.IsNullOrEmpty(_latestUpdateResult.LatestVersion)
                ? "v" + _latestUpdateResult.LatestVersion
                : "the latest version";

            DialogResult confirm = MessageBox.Show(
                this,
                "Classic Outlook must close briefly to install Drag-N-Go " + targetVer + ", and will reopen automatically once the update finishes.\n\nPlease make sure any open drafts are saved. Click OK to close Outlook and update now.",
                "Update Drag-N-Go to " + targetVer,
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Information);

            if (confirm != DialogResult.OK)
            {
                return;
            }

            string url = _latestUpdateResult.InstallerDownloadUrl;
            string fileName = _latestUpdateResult.InstallerFileName;
            string tempDir = _tempManager != null
                ? _tempManager.RootTempDir
                : System.IO.Path.Combine(System.IO.Path.GetTempPath(), "Drag-N-Go");

            _btnInstallUpdate.Enabled = false;
            _btnCheckUpdates.Enabled = false;
            _lblUpdateStatus.ForeColor = Color.FromArgb(11, 79, 138);
            _lblUpdateStatus.Text = "Downloading " + fileName + "...";

            ThreadPool.QueueUserWorkItem(delegate
            {
                try
                {
                    string downloadedPath = UpdateChecker.DownloadInstallerToTemp(url, fileName, tempDir);
                    if (IsDisposed || !IsHandleCreated) return;

                    BeginInvoke(new Action(delegate
                    {
                        try
                        {
                            bool isMachineInstall = IsInstalledMachineWideOnly();
                            string outlookExe = GetCurrentProcessExePath();

                            string args = "/autoupdate";
                            if (isMachineInstall)
                            {
                                args += " /allusers";
                            }
                            if (!string.IsNullOrEmpty(outlookExe))
                            {
                                args += " /outlook=\"" + outlookExe + "\"";
                            }

                            ProcessStartInfo psi = new ProcessStartInfo(downloadedPath, args);
                            psi.UseShellExecute = true;
                            if (isMachineInstall)
                            {
                                psi.Verb = "runas";
                            }
                            Process.Start(psi);

                            // Close Settings window and gracefully close Outlook so the updater installs & reopens Outlook
                            Close();
                            if (_requestOutlookQuit != null)
                            {
                                _requestOutlookQuit();
                            }
                        }
                        catch (Exception launchEx)
                        {
                            _btnInstallUpdate.Enabled = true;
                            _btnCheckUpdates.Enabled = true;
                            _lblUpdateStatus.ForeColor = Color.FromArgb(164, 38, 44);
                            _lblUpdateStatus.Text = "Could not start updater: " + launchEx.Message;
                        }
                    }));
                }
                catch (Exception ex)
                {
                    if (IsDisposed || !IsHandleCreated) return;
                    BeginInvoke(new Action(delegate
                    {
                        _btnInstallUpdate.Enabled = true;
                        _btnCheckUpdates.Enabled = true;
                        _lblUpdateStatus.ForeColor = Color.FromArgb(164, 38, 44);
                        _lblUpdateStatus.Text = "Download failed: " + ex.Message;
                    }));
                }
            });
        }

        private static bool IsInstalledMachineWideOnly()
        {
            try
            {
                using (Microsoft.Win32.RegistryKey cuKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\OutlookBrowserDrag.Connect", false))
                {
                    if (cuKey != null) return false;
                }
                using (Microsoft.Win32.RegistryKey lmKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\Outlook\Addins\OutlookBrowserDrag.Connect", false))
                {
                    return lmKey != null;
                }
            }
            catch
            {
                return false;
            }
        }

        private static string GetCurrentProcessExePath()
        {
            try
            {
                using (Process cur = Process.GetCurrentProcess())
                {
                    return cur.MainModule != null ? cur.MainModule.FileName : null;
                }
            }
            catch
            {
                return null;
            }
        }

        private void AddKeyValueRow(TableLayoutPanel grid, int row, string keyText, string valueText)
        {
            Label lblKey = new Label();
            lblKey.Text = keyText;
            lblKey.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            lblKey.ForeColor = Color.FromArgb(66, 74, 83);
            lblKey.AutoSize = true;
            lblKey.Margin = new Padding(0, S(4), S(14), S(4));

            Label lblVal = new Label();
            lblVal.Text = valueText;
            lblVal.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            lblVal.ForeColor = Color.FromArgb(27, 31, 35);
            lblVal.AutoSize = true;
            lblVal.MaximumSize = new Size(S(365), 0);
            lblVal.Margin = new Padding(0, S(4), 0, S(4));

            grid.Controls.Add(lblKey, 0, row);
            grid.Controls.Add(lblVal, 1, row);
        }

        private Panel CreateHorizontalDivider()
        {
            Panel host = new Panel();
            host.Dock = DockStyle.Top;
            host.Height = S(18);
            host.Padding = new Padding(0, S(9), 0, S(8));
            Panel line = new Panel();
            line.Dock = DockStyle.Top;
            line.Height = 1;
            line.BackColor = Color.FromArgb(228, 232, 237);
            host.Controls.Add(line);
            return host;
        }

        private static void OpenUrlSafe(string url)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo(url);
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch
            {
                // Ignore if default browser launch is blocked
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _logoBitmap != null)
            {
                _logoBitmap.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
