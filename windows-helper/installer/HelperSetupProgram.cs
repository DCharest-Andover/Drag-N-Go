using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

namespace DragNGoHelperSetup
{
    /// <summary>
    /// Standalone, zero-admin single-file Windows installer for Drag-N-Go Local Helper v1.0.
    /// Supports interactive double-click install AND silent IT/Intune deployment:
    ///   /silent     — Install or upgrade silently (no UI dialogs)
    ///   /uninstall  — Cleanly stop and remove Drag-N-Go Local Helper
    /// </summary>
    internal static class HelperSetupProgram
    {
        private const string VersionString = "1.0";
        private const string ResourceName = "DragNGoHelper.exe";
        private const string RunValueName = "DragNGoHelper";
        private const string UninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\DragNGoLocalHelper";

        [DllImport("shcore.dll")]
        private static extern int SetProcessDpiAwareness(int value);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        private static int Main(string[] args)
        {
            try { SetProcessDpiAwareness(2); }
            catch
            {
                try { SetProcessDPIAware(); } catch { }
            }

            bool silent = false;
            bool uninstall = false;

            for (int i = 0; i < args.Length; i++)
            {
                string a = (args[i] ?? string.Empty).Trim().ToLowerInvariant();
                if (a == "/silent" || a == "-silent" || a == "/s" || a == "/quiet" || a == "/q")
                {
                    silent = true;
                }
                else if (a == "/uninstall" || a == "-uninstall" || a == "/u")
                {
                    uninstall = true;
                }
            }

            try
            {
                if (uninstall)
                {
                    DoUninstall();
                    if (!silent)
                    {
                        MessageBox.Show(
                            "Drag-N-Go Local Helper has been uninstalled.",
                            "Drag-N-Go Local Helper Setup",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                    return 0;
                }

                string installedExe = DoInstall();
                if (!silent)
                {
                    MessageBox.Show(
                        "Drag-N-Go Local Helper v" + VersionString + " is installed and running!\r\n\r\n" +
                        "• Starts automatically when you sign into Windows.\r\n" +
                        "• Look for the Drag-N-Go icon in your system tray (or search \"Drag-N-Go Helper\" in Start).\r\n" +
                        "• Click Drag-N-Go on any email in New Outlook or Outlook on the Web to open the Drag Window.",
                        "Drag-N-Go Local Helper Setup",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
                return string.IsNullOrEmpty(installedExe) ? 1 : 0;
            }
            catch (Exception ex)
            {
                if (!silent)
                {
                    MessageBox.Show(
                        "Setup could not complete:\r\n\r\n" + ex.Message,
                        "Drag-N-Go Local Helper Setup",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                }
                return 1;
            }
        }

        private static string GetInstallDir()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Drag-N-Go",
                "Helper");
        }

        private static string GetStartMenuShortcutPath()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                "Drag-N-Go Helper.lnk");
        }

        private static void StopRunningHelper()
        {
            try
            {
                Process[] procs = Process.GetProcessesByName("DragNGoHelper");
                for (int i = 0; i < procs.Length; i++)
                {
                    try
                    {
                        procs[i].Kill();
                        procs[i].WaitForExit(3000);
                    }
                    catch { }
                    finally
                    {
                        procs[i].Dispose();
                    }
                }
                Thread.Sleep(350);
            }
            catch { }
        }

        private static string DoInstall()
        {
            StopRunningHelper();

            string installDir = GetInstallDir();
            Directory.CreateDirectory(installDir);

            string targetExe = Path.Combine(installDir, "DragNGoHelper.exe");
            string uninstallerExe = Path.Combine(installDir, "Drag-N-Go-Helper-Setup.exe");

            // Extract embedded DragNGoHelper.exe payload
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream res = asm.GetManifestResourceStream(ResourceName))
            {
                if (res == null)
                {
                    throw new InvalidOperationException("Embedded DragNGoHelper.exe payload not found.");
                }
                using (FileStream fs = new FileStream(targetExe, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    res.CopyTo(fs);
                }
            }

            // Copy this setup executable for clean Apps & Features uninstallation
            try
            {
                string selfPath = asm.Location;
                if (!string.IsNullOrEmpty(selfPath) &&
                    !string.Equals(Path.GetFullPath(selfPath), Path.GetFullPath(uninstallerExe), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(selfPath, uninstallerExe, true);
                }
            }
            catch { }

            // Register auto-start on Windows sign-in (HKCU — zero admin rights needed)
            using (RegistryKey runKey = Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
            {
                if (runKey != null)
                {
                    runKey.SetValue(RunValueName, "\"" + targetExe + "\"", RegistryValueKind.String);
                }
            }

            // Create Start Menu shortcut ("Drag-N-Go Helper") via WScript.Shell COM
            CreateStartMenuShortcut(targetExe, installDir);

            // Register in Windows Apps & Features (per-user)
            using (RegistryKey unKey = Registry.CurrentUser.CreateSubKey(UninstallSubKey))
            {
                if (unKey != null)
                {
                    unKey.SetValue("DisplayName", "Drag-N-Go Local Helper");
                    unKey.SetValue("DisplayVersion", VersionString);
                    unKey.SetValue("Publisher", "Dave Charest");
                    unKey.SetValue("DisplayIcon", targetExe);
                    unKey.SetValue("InstallLocation", installDir);
                    unKey.SetValue("NoModify", 1, RegistryValueKind.DWord);
                    unKey.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                    unKey.SetValue("UninstallString", "\"" + uninstallerExe + "\" /uninstall");
                    unKey.SetValue("QuietUninstallString", "\"" + uninstallerExe + "\" /uninstall /silent");
                }
            }

            // Launch Drag-N-Go Helper detached via explorer.exe so silent Intune/PowerShell -Wait
            // installers exit cleanly in <1s while the Helper stays running in the desktop session.
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = "explorer.exe";
            psi.Arguments = "\"" + targetExe + "\"";
            psi.UseShellExecute = true;
            Process.Start(psi);

            return targetExe;
        }

        private static void DoUninstall()
        {
            StopRunningHelper();

            try
            {
                using (RegistryKey runKey = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", true))
                {
                    if (runKey != null) runKey.DeleteValue(RunValueName, false);
                }
            }
            catch { }

            try
            {
                string lnk = GetStartMenuShortcutPath();
                if (File.Exists(lnk)) File.Delete(lnk);
            }
            catch { }

            try
            {
                Registry.CurrentUser.DeleteSubKeyTree(UninstallSubKey, false);
            }
            catch { }

            try
            {
                string installDir = GetInstallDir();
                string helperExe = Path.Combine(installDir, "DragNGoHelper.exe");
                if (File.Exists(helperExe)) File.Delete(helperExe);
            }
            catch { }
        }

        private static void CreateStartMenuShortcut(string targetExe, string workDir)
        {
            try
            {
                Type shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null) return;
                dynamic shell = Activator.CreateInstance(shellType);
                dynamic shortcut = shell.CreateShortcut(GetStartMenuShortcutPath());
                shortcut.TargetPath = targetExe;
                shortcut.WorkingDirectory = workDir;
                shortcut.IconLocation = targetExe + ",0";
                shortcut.Description = "Drag-N-Go Local Helper for New Outlook & Outlook on the Web";
                shortcut.Save();
                try { Marshal.FinalReleaseComObject(shortcut); } catch { }
                try { Marshal.FinalReleaseComObject(shell); } catch { }
            }
            catch { }
        }
    }
}
