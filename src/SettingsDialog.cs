using System;
using System.Diagnostics;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Spacious, DPI-safe tabbed Settings window opened from the icon-only Settings gear button.
    /// Tabs:
    ///   1. Settings  — Convert attached .msg files to PDF (checked by default) + local storage summary
    ///   2. About     — Version, Developer (Dave Charest), Repo link, and Check for Updates (GitHub Releases)
    ///   3. Changelog — Clean, readable formatted release history (v1.0 + Beta 0.x history)
    /// </summary>
    internal sealed class SettingsDialog : Form
    {
        private readonly AddinConfig _config;
        private readonly TempFileManager _tempManager;
        private readonly bool _isActive;
        private readonly Bitmap _logoBitmap;

        private CheckBox _chkConvertMsg;
        private Button _btnCheckUpdates;
        private Button _btnInstallUpdate;
        private Label _lblUpdateStatus;
        private LinkLabel _lnkReleasePage;
        private UpdateCheckResult _latestUpdateResult;

        public SettingsDialog(AddinConfig config, TempFileManager tempManager, bool isActive)
        {
            _config = config ?? new AddinConfig();
            _tempManager = tempManager;
            _isActive = isActive;

            Text = VersionInfo.ProductName + " Settings";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            BackColor = Color.FromArgb(245, 246, 248);
            ClientSize = new Size(560, 440);

            _logoBitmap = RibbonIconRenderer.RenderMailOutTopLeftBitmap(64, _isActive);

            // Root container with Dock layout so nothing ever overlaps or clips at any DPI
            Panel footerPanel = new Panel();
            footerPanel.Dock = DockStyle.Bottom;
            footerPanel.Height = 54;
            footerPanel.BackColor = Color.FromArgb(245, 246, 248);
            footerPanel.Padding = new Padding(16, 10, 16, 12);

            Panel footerBorder = new Panel();
            footerBorder.Dock = DockStyle.Top;
            footerBorder.Height = 1;
            footerBorder.BackColor = Color.FromArgb(221, 225, 230);
            footerPanel.Controls.Add(footerBorder);

            Button btnClose = new Button();
            btnClose.Text = "Close";
            btnClose.Size = new Size(92, 32);
            btnClose.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnClose.Location = new Point(452, 11);
            btnClose.BackColor = Color.FromArgb(0, 120, 212);
            btnClose.ForeColor = Color.White;
            btnClose.FlatStyle = FlatStyle.Flat;
            btnClose.FlatAppearance.BorderSize = 0;
            btnClose.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            btnClose.Click += delegate { Close(); };
            footerPanel.Controls.Add(btnClose);

            Panel contentHost = new Panel();
            contentHost.Dock = DockStyle.Fill;
            contentHost.Padding = new Padding(14, 14, 14, 8);

            TabControl tabs = new TabControl();
            tabs.Dock = DockStyle.Fill;
            tabs.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);

            tabs.TabPages.Add(BuildSettingsTab());
            tabs.TabPages.Add(BuildAboutTab());
            tabs.TabPages.Add(BuildChangelogTab());

            contentHost.Controls.Add(tabs);
            Controls.Add(contentHost);
            Controls.Add(footerPanel);

            AcceptButton = btnClose;
            CancelButton = btnClose;
        }

        private TabPage BuildSettingsTab()
        {
            TabPage page = new TabPage("Settings");
            page.BackColor = Color.White;
            page.Padding = new Padding(20, 18, 20, 18);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 1;
            layout.RowCount = 6;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Export heading
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Convert .msg checkbox
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Helper description
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 22f)); // Spacer / divider
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Local storage heading
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Local storage details

            Label lblExportHeading = new Label();
            lblExportHeading.Text = "Export Options";
            lblExportHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblExportHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblExportHeading.AutoSize = true;
            lblExportHeading.Margin = new Padding(0, 0, 0, 10);
            layout.Controls.Add(lblExportHeading, 0, 0);

            _chkConvertMsg = new CheckBox();
            _chkConvertMsg.Text = "Convert attached .msg files to PDF (and extract their attachments)";
            _chkConvertMsg.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            _chkConvertMsg.ForeColor = Color.FromArgb(27, 31, 35);
            _chkConvertMsg.AutoSize = true;
            _chkConvertMsg.Checked = _config.ConvertAttachedMsgToPdf;
            _chkConvertMsg.Enabled = !_config.IsConvertAttachedMsgPolicyLocked;
            _chkConvertMsg.Margin = new Padding(2, 0, 0, 6);
            _chkConvertMsg.CheckedChanged += delegate
            {
                _config.SaveConvertAttachedMsgPreference(_chkConvertMsg.Checked);
                if (_tempManager != null)
                {
                    _tempManager.Log("ConvertAttachedMsgToPdf set via Settings to: " + _chkConvertMsg.Checked);
                }
            };
            layout.Controls.Add(_chkConvertMsg, 0, 1);

            Label lblMsgHelp = new Label();
            lblMsgHelp.AutoSize = true;
            lblMsgHelp.MaximumSize = new Size(465, 0);
            lblMsgHelp.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            lblMsgHelp.ForeColor = Color.FromArgb(95, 105, 118);
            lblMsgHelp.Margin = new Padding(22, 0, 0, 0);
            lblMsgHelp.Text = _config.IsConvertAttachedMsgPolicyLocked
                ? "This setting is managed by your administrator via Group Policy."
                : "When checked, any Outlook email (.msg) attached to a dragged message is also converted to a PDF and its inner attachments are included in the drop.";
            layout.Controls.Add(lblMsgHelp, 0, 2);

            Panel divider = new Panel();
            divider.Dock = DockStyle.Fill;
            divider.Padding = new Padding(0, 11, 0, 10);
            Panel line = new Panel();
            line.Dock = DockStyle.Top;
            line.Height = 1;
            line.BackColor = Color.FromArgb(228, 232, 237);
            divider.Controls.Add(line);
            layout.Controls.Add(divider, 0, 3);

            Label lblStorageHeading = new Label();
            lblStorageHeading.Text = "Local Storage & Cleanup";
            lblStorageHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblStorageHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblStorageHeading.AutoSize = true;
            lblStorageHeading.Margin = new Padding(0, 4, 0, 10);
            layout.Controls.Add(lblStorageHeading, 0, 4);

            // Clean 2-column summary table so values never overlap or truncate awkwardly
            TableLayoutPanel infoGrid = new TableLayoutPanel();
            infoGrid.Dock = DockStyle.Top;
            infoGrid.AutoSize = true;
            infoGrid.ColumnCount = 2;
            infoGrid.RowCount = 4;
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 115f));
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            string tempPath = _tempManager != null ? _tempManager.RootTempDir : @"%TEMP%\Drag-N-Go";
            AddKeyValueRow(infoGrid, 0, "Status:", _isActive ? "Active (drag enabled)" : "Paused (click ribbon icon to resume)");
            AddKeyValueRow(infoGrid, 1, "Temp folder:", tempPath);
            AddKeyValueRow(infoGrid, 2, "Auto-cleanup:", string.Format("Every {0} minutes, plus on Outlook start & close", _config.CleanupIntervalMinutes));
            AddKeyValueRow(infoGrid, 3, "Privacy:", "100% local — no email data ever leaves your computer");

            layout.Controls.Add(infoGrid, 0, 5);
            page.Controls.Add(layout);
            return page;
        }

        private TabPage BuildAboutTab()
        {
            TabPage page = new TabPage("About");
            page.BackColor = Color.White;
            page.Padding = new Padding(20, 18, 20, 18);

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Fill;
            layout.ColumnCount = 1;
            layout.RowCount = 5;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Header row
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 18f)); // Divider
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize)); // Metadata grid
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 18f)); // Divider
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f)); // Updates section

            // App icon + name header
            TableLayoutPanel headerGrid = new TableLayoutPanel();
            headerGrid.Dock = DockStyle.Top;
            headerGrid.AutoSize = true;
            headerGrid.ColumnCount = 2;
            headerGrid.RowCount = 1;
            headerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 62f));
            headerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            PictureBox pic = new PictureBox();
            pic.Size = new Size(48, 48);
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            pic.Image = _logoBitmap;
            pic.Margin = new Padding(0, 2, 12, 0);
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
            lblApp.Margin = new Padding(0, 0, 0, 2);
            titleStack.Controls.Add(lblApp);

            Label lblTagline = new Label();
            lblTagline.Text = "Classic Outlook to Web Browser Drag-and-Drop Add-in";
            lblTagline.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            lblTagline.ForeColor = Color.FromArgb(95, 105, 118);
            lblTagline.AutoSize = true;
            lblTagline.Margin = new Padding(0);
            titleStack.Controls.Add(lblTagline);

            headerGrid.Controls.Add(titleStack, 1, 0);
            layout.Controls.Add(headerGrid, 0, 0);

            layout.Controls.Add(CreateHorizontalDivider(), 0, 1);

            // Version / Developer / GitHub details
            TableLayoutPanel metaGrid = new TableLayoutPanel();
            metaGrid.Dock = DockStyle.Top;
            metaGrid.AutoSize = true;
            metaGrid.ColumnCount = 2;
            metaGrid.RowCount = 3;
            metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 105f));
            metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            AddKeyValueRow(metaGrid, 0, "Version:", VersionInfo.DisplayVersion);
            AddKeyValueRow(metaGrid, 1, "Developer:", VersionInfo.Developer);

            Label lblRepoKey = new Label();
            lblRepoKey.Text = "GitHub:";
            lblRepoKey.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            lblRepoKey.ForeColor = Color.FromArgb(66, 74, 83);
            lblRepoKey.AutoSize = true;
            lblRepoKey.Margin = new Padding(0, 4, 8, 4);
            metaGrid.Controls.Add(lblRepoKey, 0, 2);

            LinkLabel lnkRepo = new LinkLabel();
            lnkRepo.Text = VersionInfo.RepoUrl;
            lnkRepo.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            lnkRepo.AutoSize = true;
            lnkRepo.LinkColor = Color.FromArgb(0, 120, 212);
            lnkRepo.Margin = new Padding(0, 4, 0, 4);
            lnkRepo.LinkClicked += delegate { OpenUrlSafe(VersionInfo.RepoUrl); };
            metaGrid.Controls.Add(lnkRepo, 1, 2);

            layout.Controls.Add(metaGrid, 0, 2);

            layout.Controls.Add(CreateHorizontalDivider(), 0, 3);

            // Updates section
            FlowLayoutPanel updatesPanel = new FlowLayoutPanel();
            updatesPanel.Dock = DockStyle.Fill;
            updatesPanel.FlowDirection = FlowDirection.TopDown;
            updatesPanel.WrapContents = false;

            Label lblUpdatesHeading = new Label();
            lblUpdatesHeading.Text = "Updates";
            lblUpdatesHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblUpdatesHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblUpdatesHeading.AutoSize = true;
            lblUpdatesHeading.Margin = new Padding(0, 0, 0, 8);
            updatesPanel.Controls.Add(lblUpdatesHeading);

            FlowLayoutPanel buttonRow = new FlowLayoutPanel();
            buttonRow.FlowDirection = FlowDirection.LeftToRight;
            buttonRow.AutoSize = true;
            buttonRow.WrapContents = false;
            buttonRow.Margin = new Padding(0, 0, 0, 8);

            _btnCheckUpdates = new Button();
            _btnCheckUpdates.Text = "Check for Updates";
            _btnCheckUpdates.Size = new Size(145, 31);
            _btnCheckUpdates.FlatStyle = FlatStyle.System;
            _btnCheckUpdates.Enabled = !_config.DisableUpdateCheck;
            _btnCheckUpdates.Margin = new Padding(0, 0, 8, 0);
            _btnCheckUpdates.Click += OnCheckUpdatesClick;
            buttonRow.Controls.Add(_btnCheckUpdates);

            _btnInstallUpdate = new Button();
            _btnInstallUpdate.Text = "Download && Install";
            _btnInstallUpdate.Size = new Size(145, 31);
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
            _lblUpdateStatus.MaximumSize = new Size(465, 0);
            _lblUpdateStatus.Font = new Font("Segoe UI", 9.0f, FontStyle.Regular);
            _lblUpdateStatus.ForeColor = Color.FromArgb(95, 105, 118);
            _lblUpdateStatus.Margin = new Padding(0, 0, 0, 4);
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
            page.Padding = new Padding(16, 14, 16, 14);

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
                    rtb.SelectionIndent = 14;
                    rtb.SelectionHangingIndent = 10;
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

            string url = _latestUpdateResult.InstallerDownloadUrl;
            string fileName = _latestUpdateResult.InstallerFileName;
            string tempDir = _tempManager != null ? _tempManager.RootTempDir : System.IO.Path.Combine(System.IO.Path.GetTempPath(), "Drag-N-Go");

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
                        _btnInstallUpdate.Enabled = true;
                        _btnCheckUpdates.Enabled = true;
                        _lblUpdateStatus.ForeColor = Color.FromArgb(27, 94, 32);
                        _lblUpdateStatus.Text = "Installer downloaded. Close Classic Outlook before clicking Update in the setup window.";

                        try
                        {
                            ProcessStartInfo psi = new ProcessStartInfo(downloadedPath);
                            psi.UseShellExecute = true;
                            Process.Start(psi);
                        }
                        catch (Exception launchEx)
                        {
                            MessageBox.Show(
                                this,
                                "Downloaded to:\n" + downloadedPath + "\n\nCould not launch automatically: " + launchEx.Message,
                                "Update Downloaded",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Information);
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

        private static void AddKeyValueRow(TableLayoutPanel grid, int row, string keyText, string valueText)
        {
            Label lblKey = new Label();
            lblKey.Text = keyText;
            lblKey.Font = new Font("Segoe UI", 9.2f, FontStyle.Bold);
            lblKey.ForeColor = Color.FromArgb(66, 74, 83);
            lblKey.AutoSize = true;
            lblKey.Margin = new Padding(0, 4, 8, 4);

            Label lblVal = new Label();
            lblVal.Text = valueText;
            lblVal.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            lblVal.ForeColor = Color.FromArgb(27, 31, 35);
            lblVal.AutoSize = true;
            lblVal.MaximumSize = new Size(365, 0);
            lblVal.Margin = new Padding(0, 4, 0, 4);

            grid.Controls.Add(lblKey, 0, row);
            grid.Controls.Add(lblVal, 1, row);
        }

        private static Panel CreateHorizontalDivider()
        {
            Panel host = new Panel();
            host.Dock = DockStyle.Fill;
            host.Padding = new Padding(0, 9, 0, 8);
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
