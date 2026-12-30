using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DragNGoHelper
{
    /// <summary>
    /// Spacious, Per-Monitor HiDPI-aware tabbed Settings window (Settings / About / Changelog)
    /// opened from the gear button on the Drag Window or from the Windows system tray icon.
    /// </summary>
    internal sealed class HelperSettingsDialog : Form
    {
        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        private readonly HelperSettingsConfig _config;
        private readonly HelperTempManager _tempManager;
        private readonly float _dpiScale;
        private readonly Bitmap _logoBitmap;

        public HelperSettingsDialog(HelperTempManager tempManager)
        {
            _tempManager = tempManager;
            _config = HelperSettingsConfig.Load();
            _dpiScale = DetectDpiScale();

            AutoScaleMode = AutoScaleMode.None;
            Text = "Drag-N-Go Settings";
            FormBorderStyle = FormBorderStyle.Sizable;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            BackColor = Color.FromArgb(245, 246, 248);
            ClientSize = new Size(S(580), S(510));
            MinimumSize = new Size(S(520), S(450));

            _logoBitmap = HelperIconRenderer.RenderLogoBitmap(S(56));
            try { Icon = HelperIconRenderer.CreateTrayIcon(32); } catch { }

            // Footer bar
            Panel footerPanel = new Panel();
            footerPanel.Dock = DockStyle.Bottom;
            footerPanel.Height = S(54);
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
            footerButtons.Padding = new Padding(S(16), S(10), S(16), S(10));

            Button btnClose = new Button();
            btnClose.Text = "Close";
            btnClose.Size = new Size(S(96), S(32));
            btnClose.BackColor = Color.FromArgb(0, 120, 212);
            btnClose.ForeColor = Color.White;
            btnClose.FlatStyle = FlatStyle.Flat;
            btnClose.FlatAppearance.BorderSize = 0;
            btnClose.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            btnClose.Click += delegate { Close(); };
            footerButtons.Controls.Add(btnClose);
            footerPanel.Controls.Add(footerButtons);

            // Tabs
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

        private CheckBox MakeOptionCheckbox(string text, bool isChecked, bool enabled)
        {
            CheckBox chk = new CheckBox();
            chk.Text = text;
            chk.Checked = isChecked;
            chk.Enabled = enabled;
            chk.AutoSize = true;
            chk.MaximumSize = new Size(S(490), 0);
            chk.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            chk.ForeColor = Color.FromArgb(27, 31, 35);
            chk.Margin = new Padding(0, S(3), 0, S(4));
            return chk;
        }

        private TabPage BuildSettingsTab()
        {
            TabPage page = new TabPage("Settings");
            page.BackColor = Color.White;
            page.AutoScroll = true;
            page.Padding = new Padding(S(20), S(16), S(20), S(16));

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Top;
            layout.AutoSize = true;
            layout.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            layout.ColumnCount = 1;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblHeading = new Label();
            lblHeading.Text = "Export Options";
            lblHeading.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblHeading.ForeColor = Color.FromArgb(27, 31, 35);
            lblHeading.AutoSize = true;
            lblHeading.Margin = new Padding(0, 0, 0, S(10));
            layout.Controls.Add(lblHeading);

            CheckBox chkEmail = MakeOptionCheckbox(
                "Convert attached emails (.msg, .eml) to PDF (and extract inner attachments)",
                _config.ConvertAttachedEmailToPdf,
                !_config.IsEmailPolicyLocked);
            chkEmail.CheckedChanged += delegate { _config.SaveEmailPref(chkEmail.Checked); };
            layout.Controls.Add(chkEmail);

            CheckBox chkWord = MakeOptionCheckbox(
                "Convert attached Word docs (.doc, .docx, .rtf) to PDF",
                _config.ConvertAttachedWordToPdf,
                !_config.IsWordPolicyLocked);
            chkWord.CheckedChanged += delegate { _config.SaveWordPref(chkWord.Checked); };
            layout.Controls.Add(chkWord);

            CheckBox chkExcel = MakeOptionCheckbox(
                "Convert attached Excel docs (.xls, .xlsx, .xlsm, .xlsb, .csv) to PDF",
                _config.ConvertAttachedExcelToPdf,
                !_config.IsExcelPolicyLocked);
            chkExcel.CheckedChanged += delegate { _config.SaveExcelPref(chkExcel.Checked); };
            layout.Controls.Add(chkExcel);

            CheckBox chkImages = MakeOptionCheckbox(
                "Convert attached images (HEIC, JPG, PNG, GIF, TIF, WebP, BMP) to PDF",
                _config.ConvertAttachedImagesToPdf,
                !_config.IsImagesPolicyLocked);
            chkImages.CheckedChanged += delegate { _config.SaveImagesPref(chkImages.Checked); };
            layout.Controls.Add(chkImages);

            bool anyLocked = _config.IsEmailPolicyLocked || _config.IsWordPolicyLocked ||
                             _config.IsExcelPolicyLocked || _config.IsImagesPolicyLocked;

            Label lblHelp = new Label();
            lblHelp.AutoSize = true;
            lblHelp.MaximumSize = new Size(S(490), 0);
            lblHelp.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            lblHelp.ForeColor = Color.FromArgb(95, 105, 118);
            lblHelp.Margin = new Padding(S(2), S(6), 0, S(14));
            lblHelp.Text = anyLocked
                ? "Unchecked types keep their original format. Password-protected or unreadable attachments safely keep their original format. Disabled options are managed by Group Policy."
                : "Unchecked types keep their original format. Multi-page TIFFs and iPhone HEIC photos (auto-rotated upright) are supported. Password-protected or unreadable files safely keep their original format.";
            layout.Controls.Add(lblHelp);

            Label lblStorageHead = new Label();
            lblStorageHead.Text = "Local Storage & Cleanup";
            lblStorageHead.Font = new Font("Segoe UI", 10.5f, FontStyle.Bold);
            lblStorageHead.ForeColor = Color.FromArgb(27, 31, 35);
            lblStorageHead.AutoSize = true;
            lblStorageHead.Margin = new Padding(0, S(4), 0, S(6));
            layout.Controls.Add(lblStorageHead);

            Label lblStorage = new Label();
            lblStorage.AutoSize = true;
            lblStorage.MaximumSize = new Size(S(490), 0);
            lblStorage.Font = new Font("Segoe UI", 9.0f, FontStyle.Regular);
            lblStorage.ForeColor = Color.FromArgb(72, 82, 94);
            lblStorage.Text = string.Format(
                "Staged files stay 100% local inside {0} and are cleaned up automatically every {1} minutes (and on restart). No email data ever leaves your computer.",
                _tempManager != null ? _tempManager.RootTempDir : "%TEMP%\\Drag-N-Go",
                _config.CleanupIntervalMinutes);
            layout.Controls.Add(lblStorage);

            page.Controls.Add(layout);
            return page;
        }

        private TabPage BuildAboutTab()
        {
            TabPage page = new TabPage("About");
            page.BackColor = Color.White;
            page.Padding = new Padding(S(22), S(20), S(22), S(20));

            TableLayoutPanel layout = new TableLayoutPanel();
            layout.Dock = DockStyle.Top;
            layout.AutoSize = true;
            layout.ColumnCount = 2;
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            PictureBox pic = new PictureBox();
            pic.Image = _logoBitmap;
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            pic.Size = new Size(S(52), S(52));
            pic.Margin = new Padding(0, 0, S(14), S(16));
            layout.Controls.Add(pic, 0, 0);

            Panel titleBox = new Panel();
            titleBox.AutoSize = true;
            Label lblTitle = new Label();
            lblTitle.Text = "Drag-N-Go Local Helper";
            lblTitle.Font = new Font("Segoe UI", 14f, FontStyle.Bold);
            lblTitle.ForeColor = Color.FromArgb(27, 31, 35);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(0, 0);

            Label lblSub = new Label();
            lblSub.Text = "Companion Drag Window for New Outlook & Outlook on the Web";
            lblSub.Font = new Font("Segoe UI", 9.0f, FontStyle.Regular);
            lblSub.ForeColor = Color.FromArgb(95, 105, 118);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(0, S(28));

            titleBox.Controls.Add(lblTitle);
            titleBox.Controls.Add(lblSub);
            layout.Controls.Add(titleBox, 1, 0);

            AddMetaRow(layout, 1, "Version:", "1.0");
            AddMetaRow(layout, 2, "Developer:", "Dave Charest");

            Label lblRepoKey = new Label();
            lblRepoKey.Text = "GitHub:";
            lblRepoKey.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            lblRepoKey.ForeColor = Color.FromArgb(72, 82, 94);
            lblRepoKey.AutoSize = true;
            lblRepoKey.Margin = new Padding(0, S(6), S(12), S(6));
            layout.Controls.Add(lblRepoKey, 0, 3);

            LinkLabel lnkRepo = new LinkLabel();
            lnkRepo.Text = "https://github.com/DCharest-Andover/Drag-N-Go";
            lnkRepo.AutoSize = true;
            lnkRepo.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            lnkRepo.Margin = new Padding(0, S(6), 0, S(6));
            lnkRepo.LinkClicked += delegate
            {
                try { Process.Start("https://github.com/DCharest-Andover/Drag-N-Go"); } catch { }
            };
            layout.Controls.Add(lnkRepo, 1, 3);

            page.Controls.Add(layout);
            return page;
        }

        private void AddMetaRow(TableLayoutPanel layout, int row, string key, string value)
        {
            Label k = new Label();
            k.Text = key;
            k.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            k.ForeColor = Color.FromArgb(72, 82, 94);
            k.AutoSize = true;
            k.Margin = new Padding(0, S(6), S(12), S(6));

            Label v = new Label();
            v.Text = value;
            v.Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            v.ForeColor = Color.FromArgb(27, 31, 35);
            v.AutoSize = true;
            v.Margin = new Padding(0, S(6), 0, S(6));

            layout.Controls.Add(k, 0, row);
            layout.Controls.Add(v, 1, row);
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
            rtb.Font = new Font("Segoe UI", 9.2f, FontStyle.Regular);
            rtb.Text =
                "Version 1.0 (Current Release)\r\n" +
                "  • Single-click Drag-N-Go button in New Outlook & Outlook on the Web (no dropdown, no side pane).\r\n" +
                "  • Always-on-top Drag Window anchored bottom-right above the clock supporting Firefox, Chrome, and Edge.\r\n" +
                "  • Native vector Email PDF (Edge Print-to-PDF) + native Word COM, Excel COM, and WIC Image (HEIC, multi-page TIFF, PNG, JPG, WebP, BMP) PDF conversions.\r\n" +
                "  • Auto-closes on successful drop, clicking back inside Outlook, or after 2 minutes idle.\r\n" +
                "  • 100% local %TEMP%\\Drag-N-Go storage with automatic 30-minute cleanup and GPO policy support.\r\n";

            page.Controls.Add(rtb);
            return page;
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
