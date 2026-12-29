using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Security.Principal;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Drag-N-Go Setup")]
[assembly: AssemblyDescription("Installer for Drag-N-Go Classic Outlook Add-in")]
[assembly: AssemblyCompany("Dave Charest")]
[assembly: AssemblyProduct("Drag-N-Go")]
[assembly: AssemblyVersion("1.1.0.0")]
[assembly: AssemblyFileVersion("1.1.0.0")]

namespace DragNGoSetup
{
    internal static class InstallerCore
    {
        public const string AppName = "Drag-N-Go";
        public const string Version = "1.1";
        public const string ProgId = "OutlookBrowserDrag.Connect";
        public const string Clsid = "{7C5A8E41-3B19-4F2C-9E6D-2A8D1C4B7F10}";
        public const string DllName = "OutlookBrowserDrag.dll";
        public const string RuntimeVersion = "v4.0.30319";
        public const string UninstallKeyName = "Drag-N-Go";

        public static bool IsElevated()
        {
            try
            {
                using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                {
                    WindowsPrincipal principal = new WindowsPrincipal(id);
                    return principal.IsInRole(WindowsBuiltInRole.Administrator);
                }
            }
            catch
            {
                return false;
            }
        }

        public static bool IsOutlookRunning()
        {
            try
            {
                return Process.GetProcessesByName("OUTLOOK").Length > 0;
            }
            catch
            {
                return false;
            }
        }

        public static string GetInstallDir(bool allUsers)
        {
            string baseDir = allUsers
                ? Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)
                : Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(baseDir, "Drag-N-Go");
        }

        public static bool IsInstalled(bool allUsers)
        {
            try
            {
                RegistryHive hive = allUsers ? RegistryHive.LocalMachine : RegistryHive.CurrentUser;
                RegistryView view = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
                using (RegistryKey baseKey = RegistryKey.OpenBaseKey(hive, view))
                using (RegistryKey key = baseKey.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\" + ProgId, false))
                {
                    return key != null;
                }
            }
            catch
            {
                return false;
            }
        }

        public static void Install(bool allUsers, int cleanupIntervalMinutes)
        {
            if (allUsers && !IsElevated())
            {
                throw new UnauthorizedAccessException("Installing for all users requires Administrator privileges.");
            }

            string installDir = GetInstallDir(allUsers);
            Directory.CreateDirectory(installDir);

            string dllPath = Path.Combine(installDir, DllName);
            ExtractEmbeddedDll(dllPath);

            // Copy this setup EXE into the install directory so Windows Settings -> Apps -> Uninstall works
            string currentExe = Assembly.GetExecutingAssembly().Location;
            string uninstallerPath = Path.Combine(installDir, "Drag-N-Go-Setup.exe");
            try
            {
                if (!string.Equals(currentExe, uninstallerPath, StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(currentExe, uninstallerPath, true);
                }
            }
            catch
            {
                // Non-fatal if already running from install dir
            }

            AssemblyName asmName = AssemblyName.GetAssemblyName(dllPath);
            string assemblyFullName = asmName.FullName;
            string assemblyVersion = asmName.Version.ToString();
            string codeBase = new Uri(dllPath).AbsoluteUri;
            RegistryHive hive = allUsers ? RegistryHive.LocalMachine : RegistryHive.CurrentUser;

            // Register in both 64-bit and 32-bit registry views on 64-bit Windows
            RegistryView[] views = Environment.Is64BitOperatingSystem
                ? new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 }
                : new RegistryView[] { RegistryView.Registry32 };

            for (int i = 0; i < views.Length; i++)
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, views[i]))
                {
                    // 1. ProgId -> CLSID
                    using (RegistryKey progKey = root.CreateSubKey(@"Software\Classes\" + ProgId))
                    {
                        progKey.SetValue(string.Empty, ProgId);
                    }
                    using (RegistryKey progClsidKey = root.CreateSubKey(@"Software\Classes\" + ProgId + @"\CLSID"))
                    {
                        progClsidKey.SetValue(string.Empty, Clsid);
                    }

                    // 2. CLSID -> Managed .NET InprocServer32
                    string clsidBase = @"Software\Classes\CLSID\" + Clsid;
                    using (RegistryKey clsidKey = root.CreateSubKey(clsidBase))
                    {
                        clsidKey.SetValue(string.Empty, ProgId);
                    }
                    using (RegistryKey clsidProgKey = root.CreateSubKey(clsidBase + @"\ProgId"))
                    {
                        clsidProgKey.SetValue(string.Empty, ProgId);
                    }
                    using (root.CreateSubKey(clsidBase + @"\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"))
                    {
                    }
                    using (RegistryKey inprocKey = root.CreateSubKey(clsidBase + @"\InprocServer32"))
                    {
                        inprocKey.SetValue(string.Empty, "mscoree.dll");
                        inprocKey.SetValue("ThreadingModel", "Both");
                        inprocKey.SetValue("Class", ProgId);
                        inprocKey.SetValue("Assembly", assemblyFullName);
                        inprocKey.SetValue("RuntimeVersion", RuntimeVersion);
                        inprocKey.SetValue("CodeBase", codeBase);
                    }
                    using (RegistryKey verKey = root.CreateSubKey(clsidBase + @"\InprocServer32\" + assemblyVersion))
                    {
                        verKey.SetValue("Class", ProgId);
                        verKey.SetValue("Assembly", assemblyFullName);
                        verKey.SetValue("RuntimeVersion", RuntimeVersion);
                        verKey.SetValue("CodeBase", codeBase);
                    }

                    // 3. Classic Outlook Add-in entry
                    //    LoadBehavior = 3 -> Load at startup
                    //    Consent = 2      -> Consented (Outlook 2612+ forces LoadBehavior=2 if Consent is missing or 1)
                    using (RegistryKey addinKey = root.CreateSubKey(@"Software\Microsoft\Office\Outlook\Addins\" + ProgId))
                    {
                        addinKey.SetValue("FriendlyName", AppName);
                        addinKey.SetValue("Description", "Drag Outlook emails and attachments directly into web browsers using local user temp files.");
                        addinKey.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                        addinKey.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
                        addinKey.SetValue("Consent", 2, RegistryValueKind.DWord);
                    }
                }
            }

            // 4. Default config & Windows Apps/Features Uninstall registration (primary view)
            RegistryView primaryView = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
            using (RegistryKey primaryRoot = RegistryKey.OpenBaseKey(hive, primaryView))
            {
                using (RegistryKey cfgKey = primaryRoot.CreateSubKey(@"Software\Drag-N-Go"))
                {
                    cfgKey.SetValue("CleanupIntervalMinutes", cleanupIntervalMinutes, RegistryValueKind.DWord);
                    cfgKey.SetValue("MaxFileAgeMinutes", cleanupIntervalMinutes, RegistryValueKind.DWord);
                    cfgKey.SetValue("ExportEmailAsPdf", 1, RegistryValueKind.DWord);
                    cfgKey.SetValue("IncludeAttachments", 1, RegistryValueKind.DWord);
                    cfgKey.SetValue("ExportEmailAsMsg", 0, RegistryValueKind.DWord);
                    if (cfgKey.GetValue("ConvertAttachedMsgToPdf") == null)
                    {
                        cfgKey.SetValue("ConvertAttachedMsgToPdf", 1, RegistryValueKind.DWord);
                    }
                }

                using (RegistryKey uninstKey = primaryRoot.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + UninstallKeyName))
                {
                    uninstKey.SetValue("DisplayName", AppName + " (Classic Outlook Add-in)");
                    uninstKey.SetValue("DisplayVersion", Version);
                    uninstKey.SetValue("Publisher", AppName);
                    uninstKey.SetValue("InstallLocation", installDir);
                    uninstKey.SetValue("DisplayIcon", uninstallerPath + ",0");
                    string uninstallArgs = allUsers ? " /uninstall /allusers" : " /uninstall";
                    uninstKey.SetValue("UninstallString", "\"" + uninstallerPath + "\"" + uninstallArgs);
                    uninstKey.SetValue("QuietUninstallString", "\"" + uninstallerPath + "\"" + uninstallArgs + " /silent");
                    uninstKey.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    uninstKey.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                    uninstKey.SetValue("EstimatedSize", 100, RegistryValueKind.DWord);
                }
            }

            // 5. Configure Outlook Resiliency so Classic Outlook always keeps Drag-N-Go enabled
            //    - DoNotDisableAddinList = 1 (DWORD)
            //    - Policies\...\Resiliency\AddinList = "1" (REG_SZ -> Always Enable; bypasses Outlook 2612+ auto-disable)
            //    - Clear any stale CrashingAddinList entry or per-user LoadBehavior=2 override
            try
            {
                using (RegistryKey cuRoot = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, primaryView))
                {
                    using (RegistryKey doNotDisable = cuRoot.CreateSubKey(@"Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"))
                    {
                        doNotDisable.SetValue(ProgId, 1, RegistryValueKind.DWord);
                    }
                    using (RegistryKey cuPolAddinList = cuRoot.CreateSubKey(@"Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList"))
                    {
                        cuPolAddinList.SetValue(ProgId, "1", RegistryValueKind.String);
                    }
                    using (RegistryKey crashKey = cuRoot.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Resiliency\CrashingAddinList", true))
                    {
                        if (crashKey != null) crashKey.DeleteValue(ProgId, false);
                    }
                    if (allUsers)
                    {
                        // Remove any stale per-user LoadBehavior=2 override that would mask an HKLM install
                        using (RegistryKey cuAddin = cuRoot.OpenSubKey(@"Software\Microsoft\Office\Outlook\Addins\" + ProgId, true))
                        {
                            if (cuAddin != null)
                            {
                                cuAddin.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                                cuAddin.SetValue("Consent", 2, RegistryValueKind.DWord);
                            }
                        }
                    }
                }
            }
            catch
            {
                // Best effort
            }

            if (allUsers)
            {
                try
                {
                    using (RegistryKey lmRoot = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, primaryView))
                    using (RegistryKey polAddinList = lmRoot.CreateSubKey(@"SOFTWARE\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList"))
                    {
                        polAddinList.SetValue(ProgId, "1", RegistryValueKind.String);
                    }
                }
                catch { }
            }
        }

        public static void Uninstall(bool allUsers)
        {
            if (allUsers && !IsElevated())
            {
                throw new UnauthorizedAccessException("Uninstalling for all users requires Administrator privileges.");
            }

            RegistryHive hive = allUsers ? RegistryHive.LocalMachine : RegistryHive.CurrentUser;
            RegistryView[] views = Environment.Is64BitOperatingSystem
                ? new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 }
                : new RegistryView[] { RegistryView.Registry32 };

            for (int i = 0; i < views.Length; i++)
            {
                using (RegistryKey root = RegistryKey.OpenBaseKey(hive, views[i]))
                {
                    DeleteSubKeySafe(root, @"Software\Classes\" + ProgId);
                    DeleteSubKeySafe(root, @"Software\Classes\CLSID\" + Clsid);
                    DeleteSubKeySafe(root, @"Software\Microsoft\Office\Outlook\Addins\" + ProgId);
                }
            }

            RegistryView primaryView = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
            using (RegistryKey primaryRoot = RegistryKey.OpenBaseKey(hive, primaryView))
            {
                DeleteSubKeySafe(primaryRoot, @"Software\Drag-N-Go");
                DeleteSubKeySafe(primaryRoot, @"Software\OutlookBrowserDrag");
                DeleteSubKeySafe(primaryRoot, @"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + UninstallKeyName);
            }

            try
            {
                using (RegistryKey cuRoot = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, primaryView))
                {
                    using (RegistryKey resKey = cuRoot.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList", true))
                    {
                        if (resKey != null) resKey.DeleteValue(ProgId, false);
                    }
                    using (RegistryKey polKey = cuRoot.OpenSubKey(@"Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList", true))
                    {
                        if (polKey != null) polKey.DeleteValue(ProgId, false);
                    }
                }
            }
            catch { }

            string installDir = GetInstallDir(allUsers);
            if (Directory.Exists(installDir))
            {
                try
                {
                    string dllPath = Path.Combine(installDir, DllName);
                    if (File.Exists(dllPath))
                    {
                        File.Delete(dllPath);
                    }
                    // If not currently executing from inside installDir, remove whole folder
                    string currentExe = Assembly.GetExecutingAssembly().Location;
                    if (!currentExe.StartsWith(installDir, StringComparison.OrdinalIgnoreCase))
                    {
                        Directory.Delete(installDir, true);
                    }
                }
                catch { }
            }

            string[] tempDirs = new string[]
            {
                Path.Combine(Path.GetTempPath(), "Drag-N-Go"),
                Path.Combine(Path.GetTempPath(), "OutlookBrowserDrag")
            };
            for (int t = 0; t < tempDirs.Length; t++)
            {
                if (Directory.Exists(tempDirs[t]))
                {
                    try { Directory.Delete(tempDirs[t], true); } catch { }
                }
            }
        }

        private static void ExtractEmbeddedDll(string targetPath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream stream = asm.GetManifestResourceStream(DllName))
            {
                if (stream == null)
                {
                    throw new InvalidOperationException("Embedded payload " + DllName + " was not found inside this setup executable.");
                }

                try
                {
                    using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        stream.CopyTo(fs);
                    }
                }
                catch (IOException)
                {
                    throw new IOException("Classic Outlook is currently locking " + DllName + ". Please close Classic Outlook completely and try again.");
                }
            }
        }

        private static void DeleteSubKeySafe(RegistryKey root, string path)
        {
            try { root.DeleteSubKeyTree(path, false); } catch { }
        }
    }

    internal sealed class SetupForm : Form
    {
        private readonly Label _lblStatus;
        private readonly Label _lblWarning;
        private readonly CheckBox _chkAllUsers;
        private readonly Button _btnInstall;
        private readonly Button _btnUninstall;
        private readonly Button _btnClose;

        public SetupForm(bool defaultAllUsers, bool startOnUninstall)
        {
            Text = "Drag-N-Go Setup v" + InstallerCore.Version;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(440, 295);
            BackColor = Color.FromArgb(245, 246, 248);
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location);
            }
            catch { }

            // Header panel
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 82;
            header.BackColor = Color.White;
            header.Padding = new Padding(16, 14, 16, 12);

            PictureBox pic = new PictureBox();
            pic.Size = new Size(48, 48);
            pic.Location = new Point(16, 17);
            pic.SizeMode = PictureBoxSizeMode.Zoom;
            if (Icon != null)
            {
                pic.Image = Icon.ToBitmap();
            }

            Label lblTitle = new Label();
            lblTitle.Text = "Drag-N-Go v" + InstallerCore.Version + " for Classic Outlook";
            lblTitle.Font = new Font("Segoe UI", 12.5f, FontStyle.Bold);
            lblTitle.ForeColor = Color.FromArgb(27, 31, 35);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(76, 16);

            Label lblSub = new Label();
            lblSub.Text = "Drag emails and attachments straight into any browser.\n100% local — no data ever leaves your computer.";
            lblSub.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            lblSub.ForeColor = Color.FromArgb(90, 98, 108);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(77, 41);

            Panel divider = new Panel();
            divider.Dock = DockStyle.Bottom;
            divider.Height = 1;
            divider.BackColor = Color.FromArgb(221, 225, 230);

            header.Controls.Add(pic);
            header.Controls.Add(lblTitle);
            header.Controls.Add(lblSub);
            header.Controls.Add(divider);
            Controls.Add(header);

            // Body controls
            _lblStatus = new Label();
            _lblStatus.Location = new Point(18, 98);
            _lblStatus.Size = new Size(404, 38);
            _lblStatus.ForeColor = Color.FromArgb(36, 41, 47);
            Controls.Add(_lblStatus);

            _lblWarning = new Label();
            _lblWarning.Location = new Point(18, 140);
            _lblWarning.Size = new Size(404, 34);
            _lblWarning.ForeColor = Color.FromArgb(156, 87, 0);
            _lblWarning.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            Controls.Add(_lblWarning);

            _chkAllUsers = new CheckBox();
            _chkAllUsers.Text = "Install for all users on this computer (requires Administrator)";
            _chkAllUsers.AutoSize = true;
            _chkAllUsers.Location = new Point(18, 184);
            _chkAllUsers.Checked = defaultAllUsers;
            _chkAllUsers.CheckedChanged += delegate { RefreshState(); };
            Controls.Add(_chkAllUsers);

            Label lblInfo = new Label();
            lblInfo.Text = "Temp files are saved to %TEMP%\\Drag-N-Go and cleaned every 30 min + on Outlook start/close.";
            lblInfo.Location = new Point(18, 210);
            lblInfo.Size = new Size(404, 30);
            lblInfo.Font = new Font("Segoe UI", 8.2f, FontStyle.Regular);
            lblInfo.ForeColor = Color.FromArgb(108, 119, 133);
            Controls.Add(lblInfo);

            // Footer buttons
            _btnInstall = new Button();
            _btnInstall.Text = "Install";
            _btnInstall.Size = new Size(118, 32);
            _btnInstall.Location = new Point(18, 248);
            _btnInstall.BackColor = Color.FromArgb(0, 120, 212);
            _btnInstall.ForeColor = Color.White;
            _btnInstall.FlatStyle = FlatStyle.Flat;
            _btnInstall.FlatAppearance.BorderSize = 0;
            _btnInstall.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            _btnInstall.Click += OnInstallClick;
            Controls.Add(_btnInstall);

            _btnUninstall = new Button();
            _btnUninstall.Text = "Uninstall";
            _btnUninstall.Size = new Size(96, 32);
            _btnUninstall.Location = new Point(144, 248);
            _btnUninstall.FlatStyle = FlatStyle.System;
            _btnUninstall.Click += OnUninstallClick;
            Controls.Add(_btnUninstall);

            _btnClose = new Button();
            _btnClose.Text = "Close";
            _btnClose.Size = new Size(84, 32);
            _btnClose.Location = new Point(338, 248);
            _btnClose.FlatStyle = FlatStyle.System;
            _btnClose.Click += delegate { Close(); };
            Controls.Add(_btnClose);

            RefreshState();

            if (startOnUninstall)
            {
                Shown += delegate
                {
                    DialogResult confirm = MessageBox.Show(
                        this,
                        "Uninstall Drag-N-Go from Classic Outlook?",
                        "Uninstall Drag-N-Go",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);
                    if (confirm == DialogResult.Yes)
                    {
                        OnUninstallClick(this, EventArgs.Empty);
                    }
                };
            }
        }

        private void RefreshState()
        {
            bool allUsers = _chkAllUsers.Checked;
            bool installedUser = InstallerCore.IsInstalled(false);
            bool installedMachine = InstallerCore.IsInstalled(true);
            bool installedSelected = allUsers ? installedMachine : installedUser;

            if (installedMachine && installedUser)
            {
                _lblStatus.Text = "Status: Installed (Current User & All Users)\nLocation: " + InstallerCore.GetInstallDir(allUsers);
            }
            else if (installedMachine)
            {
                _lblStatus.Text = "Status: Installed for All Users\nLocation: " + InstallerCore.GetInstallDir(true);
            }
            else if (installedUser)
            {
                _lblStatus.Text = "Status: Installed for Current User\nLocation: " + InstallerCore.GetInstallDir(false);
            }
            else
            {
                _lblStatus.Text = "Status: Not installed yet\nWill install to: " + InstallerCore.GetInstallDir(allUsers);
            }

            _btnInstall.Text = installedSelected ? "Update" : "Install";
            _btnUninstall.Enabled = installedSelected;

            if (InstallerCore.IsOutlookRunning())
            {
                _lblWarning.Text = "Classic Outlook is currently open. Close Outlook completely before installing or updating, then reopen it to see Drag-N-Go on the ribbon.";
            }
            else
            {
                _lblWarning.Text = "Ready. After installing, open Classic Outlook and look for Drag-N-Go on the right side of the Home ribbon.";
                _lblWarning.ForeColor = Color.FromArgb(27, 94, 32);
            }
        }

        private void OnInstallClick(object sender, EventArgs e)
        {
            bool allUsers = _chkAllUsers.Checked;
            if (allUsers && !InstallerCore.IsElevated())
            {
                RelaunchElevated("/allusers");
                return;
            }

            try
            {
                InstallerCore.Install(allUsers, 30);
                RefreshState();
                MessageBox.Show(
                    this,
                    "Drag-N-Go was installed successfully!\n\nClose Classic Outlook completely (if open) and reopen it.\nYou will see the 'Drag-N-Go' icon on the far right side of the Home ribbon.",
                    "Drag-N-Go Installed",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Installation Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnUninstallClick(object sender, EventArgs e)
        {
            bool allUsers = _chkAllUsers.Checked;
            if (allUsers && !InstallerCore.IsElevated())
            {
                RelaunchElevated("/uninstall /allusers");
                return;
            }

            try
            {
                InstallerCore.Uninstall(allUsers);
                RefreshState();
                MessageBox.Show(
                    this,
                    "Drag-N-Go has been uninstalled and temporary files were cleaned up.\nRestart Classic Outlook if it was open.",
                    "Drag-N-Go Uninstalled",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Uninstall Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RelaunchElevated(string args)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = Assembly.GetExecutingAssembly().Location;
                psi.Arguments = args;
                psi.UseShellExecute = true;
                psi.Verb = "runas";
                Process.Start(psi);
                Close();
            }
            catch
            {
                // User cancelled UAC prompt
            }
        }
    }

    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            bool silent = false;
            bool uninstall = false;
            bool allUsers = false;
            int intervalMinutes = 30;

            for (int i = 0; i < args.Length; i++)
            {
                string arg = (args[i] ?? string.Empty).Trim().ToLowerInvariant();
                if (arg == "/silent" || arg == "-silent" || arg == "/s" || arg == "/quiet" || arg == "/q")
                {
                    silent = true;
                }
                else if (arg == "/uninstall" || arg == "-uninstall" || arg == "/u")
                {
                    uninstall = true;
                }
                else if (arg == "/allusers" || arg == "-allusers" || arg == "/machine")
                {
                    allUsers = true;
                }
                else if (arg.StartsWith("/interval=") || arg.StartsWith("-interval="))
                {
                    int parsed;
                    if (int.TryParse(arg.Substring(10), out parsed) && parsed >= 1 && parsed <= 1440)
                    {
                        intervalMinutes = parsed;
                    }
                }
            }

            if (silent)
            {
                try
                {
                    if (uninstall)
                    {
                        InstallerCore.Uninstall(allUsers);
                    }
                    else
                    {
                        InstallerCore.Install(allUsers, intervalMinutes);
                    }
                    return 0;
                }
                catch
                {
                    return 1;
                }
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm(allUsers, uninstall));
            return 0;
        }
    }
}
