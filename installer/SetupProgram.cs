using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

[assembly: AssemblyTitle("Drag-N-Go Setup")]
[assembly: AssemblyDescription("Installer for Drag-N-Go Classic Outlook Add-in")]
[assembly: AssemblyCompany("Dave Charest")]
[assembly: AssemblyProduct("Drag-N-Go")]
[assembly: AssemblyVersion("1.3.0.0")]
[assembly: AssemblyFileVersion("1.3.0.0")]

namespace DragNGoSetup
{
    internal static class InstallerCore
    {
        public const string AppName = "Drag-N-Go";
        public const string Version = "1.3";
        public const string ProgId = "OutlookBrowserDrag.Connect";
        public const string Clsid = "{7C5A8E41-3B19-4F2C-9E6D-2A8D1C4B7F10}";
        public const string DllName = "OutlookBrowserDrag.dll";
        public const string RuntimeVersion = "v4.0.30319";
        public const string UninstallKeyName = "Drag-N-Go";

        [DllImport("user32.dll")]
        public static extern uint GetDpiForWindow(IntPtr hwnd);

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

        public static string DetectRunningOutlookExePath()
        {
            try
            {
                Process[] procs = Process.GetProcessesByName("OUTLOOK");
                for (int i = 0; i < procs.Length; i++)
                {
                    try
                    {
                        if (procs[i].MainModule != null && !string.IsNullOrEmpty(procs[i].MainModule.FileName))
                        {
                            return procs[i].MainModule.FileName;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            string[] fallbacks = new string[]
            {
                @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
                @"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE",
                @"C:\Program Files\Microsoft Office\Office16\OUTLOOK.EXE",
                @"C:\Program Files (x86)\Microsoft Office\Office16\OUTLOOK.EXE"
            };
            for (int i = 0; i < fallbacks.Length; i++)
            {
                if (File.Exists(fallbacks[i])) return fallbacks[i];
            }
            return null;
        }

        /// <summary>
        /// Requests a graceful close of all running Classic Outlook windows (allowing Outlook
        /// to prompt for unsaved drafts if needed).
        /// </summary>
        public static void RequestGracefulOutlookClose()
        {
            try
            {
                Process[] procs = Process.GetProcessesByName("OUTLOOK");
                for (int i = 0; i < procs.Length; i++)
                {
                    try
                    {
                        procs[i].CloseMainWindow();
                    }
                    catch { }
                }
            }
            catch { }
        }

        public static void LaunchOutlook(string outlookExePath)
        {
            try
            {
                string target = !string.IsNullOrEmpty(outlookExePath) && File.Exists(outlookExePath)
                    ? outlookExePath
                    : DetectRunningOutlookExePath();

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = !string.IsNullOrEmpty(target) ? target : "outlook.exe";
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch
            {
                // Non-fatal if Outlook cannot be auto-launched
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
            ExtractEmbeddedDllWithRetry(dllPath);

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
                    if (cfgKey.GetValue("ConvertAttachedWordToPdf") == null)
                    {
                        cfgKey.SetValue("ConvertAttachedWordToPdf", 0, RegistryValueKind.DWord);
                    }
                    if (cfgKey.GetValue("ConvertAttachedExcelToPdf") == null)
                    {
                        cfgKey.SetValue("ConvertAttachedExcelToPdf", 0, RegistryValueKind.DWord);
                    }
                    if (cfgKey.GetValue("ConvertAttachedImagesToPdf") == null)
                    {
                        cfgKey.SetValue("ConvertAttachedImagesToPdf", 0, RegistryValueKind.DWord);
                    }
                }

                using (RegistryKey uninstKey = primaryRoot.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + UninstallKeyName))
                {
                    uninstKey.SetValue("DisplayName", AppName + " (Classic Outlook Add-in)");
                    uninstKey.SetValue("DisplayVersion", Version);
                    uninstKey.SetValue("Publisher", "Dave Charest");
                    uninstKey.SetValue("InstallLocation", installDir);
                    uninstKey.SetValue("DisplayIcon", uninstallerPath + ",0");
                    string uninstallArgs = allUsers ? " /uninstall /allusers" : " /uninstall";
                    uninstKey.SetValue("UninstallString", "\"" + uninstallerPath + "\"" + uninstallArgs);
                    uninstKey.SetValue("QuietUninstallString", "\"" + uninstallerPath + "\"" + uninstallArgs + " /silent");
                    uninstKey.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    uninstKey.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                    uninstKey.SetValue("EstimatedSize", 120, RegistryValueKind.DWord);
                }
            }

            // 5. Configure Outlook Resiliency so Classic Outlook always keeps Drag-N-Go enabled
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
            catch { }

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

        private static void ExtractEmbeddedDllWithRetry(string targetPath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            Exception lastIoErr = null;

            // Brief retry handles the tiny window right after OUTLOOK.EXE finishes releasing file locks
            for (int attempt = 0; attempt < 15; attempt++)
            {
                try
                {
                    using (Stream stream = asm.GetManifestResourceStream(DllName))
                    {
                        if (stream == null)
                        {
                            throw new InvalidOperationException("Embedded payload " + DllName + " was not found inside this setup executable.");
                        }

                        using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None))
                        {
                            stream.CopyTo(fs);
                        }
                    }
                    return;
                }
                catch (IOException ex)
                {
                    lastIoErr = ex;
                    Thread.Sleep(250);
                }
                catch (UnauthorizedAccessException ex)
                {
                    lastIoErr = ex;
                    Thread.Sleep(250);
                }
            }

            throw new IOException("Classic Outlook is still locking " + DllName + ". Please close Classic Outlook completely and try again.", lastIoErr);
        }

        private static void DeleteSubKeySafe(RegistryKey root, string path)
        {
            try { root.DeleteSubKeyTree(path, false); } catch { }
        }
    }

    /// <summary>
    /// Compact progress window used during /autoupdate (launched from Settings -> About -> Install)
    /// or when closing Outlook automatically during manual Update.
    /// Waits for OUTLOOK.EXE to exit, applies the update, and reopens Classic Outlook automatically.
    /// </summary>
    internal sealed class AutoUpdateForm : Form
    {
        private readonly bool _allUsers;
        private readonly int _intervalMinutes;
        private readonly string _outlookExePath;
        private readonly float _dpiScale;
        private readonly Label _lblStep;
        private readonly Button _btnCancel;
        private volatile bool _cancelled;

        public AutoUpdateForm(bool allUsers, int intervalMinutes, string outlookExePath)
        {
            _allUsers = allUsers;
            _intervalMinutes = intervalMinutes;
            _outlookExePath = !string.IsNullOrEmpty(outlookExePath)
                ? outlookExePath
                : InstallerCore.DetectRunningOutlookExePath();

            _dpiScale = DetectDpi();
            AutoScaleMode = AutoScaleMode.None;
            Text = "Updating Drag-N-Go to v" + InstallerCore.Version;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;
            BackColor = Color.White;
            Font = new Font("Segoe UI", 9.5f, FontStyle.Regular);
            ClientSize = new Size(S(430), S(168));

            try
            {
                Icon = Icon.ExtractAssociatedIcon(Assembly.GetExecutingAssembly().Location);
            }
            catch { }

            Label lblTitle = new Label();
            lblTitle.Text = "Updating Drag-N-Go to v" + InstallerCore.Version + "...";
            lblTitle.Font = new Font("Segoe UI", 11.5f, FontStyle.Bold);
            lblTitle.ForeColor = Color.FromArgb(27, 31, 35);
            lblTitle.AutoSize = true;
            lblTitle.Location = new Point(S(20), S(18));
            Controls.Add(lblTitle);

            _lblStep = new Label();
            _lblStep.Text = "Waiting for Classic Outlook to close...";
            _lblStep.ForeColor = Color.FromArgb(82, 92, 104);
            _lblStep.Location = new Point(S(20), S(48));
            _lblStep.Size = new Size(S(390), S(38));
            Controls.Add(_lblStep);

            ProgressBar bar = new ProgressBar();
            bar.Style = ProgressBarStyle.Marquee;
            bar.MarqueeAnimationSpeed = 25;
            bar.Location = new Point(S(20), S(90));
            bar.Size = new Size(S(390), S(18));
            Controls.Add(bar);

            _btnCancel = new Button();
            _btnCancel.Text = "Cancel";
            _btnCancel.Size = new Size(S(88), S(30));
            _btnCancel.Location = new Point(S(322), S(122));
            _btnCancel.FlatStyle = FlatStyle.System;
            _btnCancel.Click += delegate
            {
                _cancelled = true;
                Close();
            };
            Controls.Add(_btnCancel);

            Shown += delegate
            {
                ThreadPool.QueueUserWorkItem(RunUpdateWorker);
            };
        }

        private float DetectDpi()
        {
            try
            {
                uint d = InstallerCore.GetDpiForWindow(Handle);
                if (d >= 96) return d / 96f;
            }
            catch { }
            return 1.0f;
        }

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }

        private void SetStepText(string text)
        {
            if (IsDisposed || !IsHandleCreated) return;
            try
            {
                BeginInvoke(new Action(delegate { _lblStep.Text = text; }));
            }
            catch { }
        }

        private void RunUpdateWorker(object state)
        {
            try
            {
                // Give Outlook ~600ms to process Quit() from the add-in, then also send graceful CloseMainWindow if still open
                Thread.Sleep(600);
                int waitedMs = 0;
                bool sentFallbackClose = false;

                while (InstallerCore.IsOutlookRunning())
                {
                    if (_cancelled) return;

                    if (!sentFallbackClose && waitedMs >= 1500)
                    {
                        sentFallbackClose = true;
                        InstallerCore.RequestGracefulOutlookClose();
                    }

                    if (waitedMs >= 4000)
                    {
                        SetStepText("Waiting for Classic Outlook to finish closing (save any open drafts if prompted)...");
                    }

                    Thread.Sleep(300);
                    waitedMs += 300;
                }

                if (_cancelled) return;

                SetStepText("Installing Drag-N-Go v" + InstallerCore.Version + "...");
                InstallerCore.Install(_allUsers, _intervalMinutes);

                if (_cancelled) return;

                SetStepText("Update complete! Reopening Classic Outlook...");
                InstallerCore.LaunchOutlook(_outlookExePath);
                Thread.Sleep(1100);

                if (!IsDisposed && IsHandleCreated)
                {
                    BeginInvoke(new Action(delegate { Close(); }));
                }
            }
            catch (Exception ex)
            {
                if (!IsDisposed && IsHandleCreated)
                {
                    BeginInvoke(new Action(delegate
                    {
                        MessageBox.Show(this, ex.Message, "Update Failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        Close();
                    }));
                }
            }
        }
    }

    internal sealed class SetupForm : Form
    {
        private readonly float _dpiScale;
        private readonly Label _lblStatus;
        private readonly Label _lblWarning;
        private readonly CheckBox _chkAllUsers;
        private readonly Button _btnInstall;
        private readonly Button _btnUninstall;
        private readonly Button _btnClose;

        public SetupForm(bool defaultAllUsers, bool startOnUninstall)
        {
            _dpiScale = DetectDpi();
            AutoScaleMode = AutoScaleMode.None;
            Text = "Drag-N-Go Setup v" + InstallerCore.Version;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(S(470), S(320));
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
            header.Height = S(86);
            header.BackColor = Color.White;

            PictureBox pic = new PictureBox();
            pic.Size = new Size(S(48), S(48));
            pic.Location = new Point(S(16), S(18));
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
            lblTitle.Location = new Point(S(76), S(16));

            Label lblSub = new Label();
            lblSub.Text = "Drag emails and attachments straight into any browser.\n100% local — no email data ever leaves your computer.";
            lblSub.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            lblSub.ForeColor = Color.FromArgb(90, 98, 108);
            lblSub.AutoSize = true;
            lblSub.Location = new Point(S(77), S(42));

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
            _lblStatus.Location = new Point(S(18), S(100));
            _lblStatus.Size = new Size(S(434), S(42));
            _lblStatus.ForeColor = Color.FromArgb(36, 41, 47);
            Controls.Add(_lblStatus);

            _lblWarning = new Label();
            _lblWarning.Location = new Point(S(18), S(146));
            _lblWarning.Size = new Size(S(434), S(40));
            _lblWarning.Font = new Font("Segoe UI", 8.8f, FontStyle.Regular);
            Controls.Add(_lblWarning);

            _chkAllUsers = new CheckBox();
            _chkAllUsers.Text = "Install for all users on this computer (requires Administrator)";
            _chkAllUsers.AutoSize = true;
            _chkAllUsers.Location = new Point(S(18), S(194));
            _chkAllUsers.Checked = defaultAllUsers;
            _chkAllUsers.CheckedChanged += delegate { RefreshState(); };
            Controls.Add(_chkAllUsers);

            Label lblInfo = new Label();
            lblInfo.Text = "Temp files are saved to %TEMP%\\Drag-N-Go and cleaned every 30 min + on Outlook start/close.";
            lblInfo.Location = new Point(S(18), S(222));
            lblInfo.Size = new Size(S(434), S(34));
            lblInfo.Font = new Font("Segoe UI", 8.2f, FontStyle.Regular);
            lblInfo.ForeColor = Color.FromArgb(108, 119, 133);
            Controls.Add(lblInfo);

            // Footer buttons
            _btnInstall = new Button();
            _btnInstall.Text = "Install";
            _btnInstall.Size = new Size(S(120), S(34));
            _btnInstall.Location = new Point(S(18), S(268));
            _btnInstall.BackColor = Color.FromArgb(0, 120, 212);
            _btnInstall.ForeColor = Color.White;
            _btnInstall.FlatStyle = FlatStyle.Flat;
            _btnInstall.FlatAppearance.BorderSize = 0;
            _btnInstall.Font = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            _btnInstall.Click += OnInstallClick;
            Controls.Add(_btnInstall);

            _btnUninstall = new Button();
            _btnUninstall.Text = "Uninstall";
            _btnUninstall.Size = new Size(S(100), S(34));
            _btnUninstall.Location = new Point(S(146), S(268));
            _btnUninstall.FlatStyle = FlatStyle.System;
            _btnUninstall.Click += OnUninstallClick;
            Controls.Add(_btnUninstall);

            _btnClose = new Button();
            _btnClose.Text = "Close";
            _btnClose.Size = new Size(S(88), S(34));
            _btnClose.Location = new Point(S(364), S(268));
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

        private float DetectDpi()
        {
            try
            {
                uint d = InstallerCore.GetDpiForWindow(Handle);
                if (d >= 96) return d / 96f;
            }
            catch { }
            return 1.0f;
        }

        private int S(int px) { return (int)Math.Round(px * _dpiScale); }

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
                _lblWarning.ForeColor = Color.FromArgb(156, 87, 0);
                _lblWarning.Text = "Classic Outlook is currently running. Clicking " + _btnInstall.Text + " will offer to close Outlook automatically, install, and reopen it.";
            }
            else
            {
                _lblWarning.ForeColor = Color.FromArgb(27, 94, 32);
                _lblWarning.Text = "Ready. After installing, open Classic Outlook and look for Drag-N-Go on the right side of the Home ribbon.";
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

            // If Classic Outlook is open, offer a clean one-click close -> update -> reopen!
            if (InstallerCore.IsOutlookRunning())
            {
                DialogResult res = MessageBox.Show(
                    this,
                    "Classic Outlook must close briefly to complete installation, and will reopen automatically once finished.\n\nMake sure any open drafts are saved. Close Classic Outlook and continue?",
                    "Close Classic Outlook to Continue",
                    MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Information);

                if (res != DialogResult.OK)
                {
                    return;
                }

                string outlookPath = InstallerCore.DetectRunningOutlookExePath();
                InstallerCore.RequestGracefulOutlookClose();
                Hide();
                using (AutoUpdateForm progress = new AutoUpdateForm(allUsers, 30, outlookPath))
                {
                    progress.ShowDialog();
                }
                Close();
                return;
            }

            try
            {
                InstallerCore.Install(allUsers, 30);
                RefreshState();
                MessageBox.Show(
                    this,
                    "Drag-N-Go v" + InstallerCore.Version + " was installed successfully!\n\nOpen Classic Outlook to see Drag-N-Go on the far right side of the Home ribbon.",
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
            catch { }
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
            bool autoUpdate = false;
            int intervalMinutes = 30;
            string outlookPath = null;

            for (int i = 0; i < args.Length; i++)
            {
                string raw = (args[i] ?? string.Empty).Trim();
                string arg = raw.ToLowerInvariant();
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
                else if (arg == "/autoupdate" || arg == "-autoupdate")
                {
                    autoUpdate = true;
                }
                else if (arg.StartsWith("/interval=") || arg.StartsWith("-interval="))
                {
                    int parsed;
                    if (int.TryParse(arg.Substring(10), out parsed) && parsed >= 1 && parsed <= 1440)
                    {
                        intervalMinutes = parsed;
                    }
                }
                else if (arg.StartsWith("/outlook=") || arg.StartsWith("-outlook="))
                {
                    outlookPath = raw.Substring(9).Trim('"');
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

            if (autoUpdate)
            {
                Application.Run(new AutoUpdateForm(allUsers, intervalMinutes, outlookPath));
                return 0;
            }

            Application.Run(new SetupForm(allUsers, uninstall));
            return 0;
        }
    }
}
