using System;
using Microsoft.Win32;

namespace DragNGoHelper
{
    /// <summary>
    /// Reads and saves Export Options in HKCU\SOFTWARE\Drag-N-Go while respecting
    /// IT GPO policy locks under HKLM\SOFTWARE\Policies\Drag-N-Go (exact parity with Classic v1.3).
    /// </summary>
    internal sealed class HelperSettingsConfig
    {
        private const string PolicySubKey = @"SOFTWARE\Policies\Drag-N-Go";
        private const string AppSubKey = @"SOFTWARE\Drag-N-Go";

        public bool ConvertAttachedEmailToPdf { get; set; }
        public bool IsEmailPolicyLocked { get; private set; }

        public bool ConvertAttachedWordToPdf { get; set; }
        public bool IsWordPolicyLocked { get; private set; }

        public bool ConvertAttachedExcelToPdf { get; set; }
        public bool IsExcelPolicyLocked { get; private set; }

        public bool ConvertAttachedImagesToPdf { get; set; }
        public bool IsImagesPolicyLocked { get; private set; }

        public int CleanupIntervalMinutes { get; private set; }

        public static HelperSettingsConfig Load()
        {
            HelperSettingsConfig cfg = new HelperSettingsConfig();

            bool locked;
            cfg.ConvertAttachedEmailToPdf = ReadPolicyBool("ConvertAttachedMsgToPdf", true, out locked);
            cfg.IsEmailPolicyLocked = locked;

            cfg.ConvertAttachedWordToPdf = ReadPolicyBool("ConvertAttachedWordToPdf", false, out locked);
            cfg.IsWordPolicyLocked = locked;

            cfg.ConvertAttachedExcelToPdf = ReadPolicyBool("ConvertAttachedExcelToPdf", false, out locked);
            cfg.IsExcelPolicyLocked = locked;

            cfg.ConvertAttachedImagesToPdf = ReadPolicyBool("ConvertAttachedImagesToPdf", false, out locked);
            cfg.IsImagesPolicyLocked = locked;

            int mins = ReadDword(Registry.LocalMachine, PolicySubKey, "CleanupIntervalMinutes", -1);
            if (mins < 1) mins = ReadDword(Registry.LocalMachine, AppSubKey, "CleanupIntervalMinutes", -1);
            if (mins < 1) mins = ReadDword(Registry.CurrentUser, AppSubKey, "CleanupIntervalMinutes", 30);
            if (mins < 1) mins = 1;
            if (mins > 1440) mins = 1440;
            cfg.CleanupIntervalMinutes = mins;

            return cfg;
        }

        public void SaveEmailPref(bool val)
        {
            if (IsEmailPolicyLocked) return;
            ConvertAttachedEmailToPdf = val;
            WriteUserDword("ConvertAttachedMsgToPdf", val ? 1 : 0);
        }

        public void SaveWordPref(bool val)
        {
            if (IsWordPolicyLocked) return;
            ConvertAttachedWordToPdf = val;
            WriteUserDword("ConvertAttachedWordToPdf", val ? 1 : 0);
        }

        public void SaveExcelPref(bool val)
        {
            if (IsExcelPolicyLocked) return;
            ConvertAttachedExcelToPdf = val;
            WriteUserDword("ConvertAttachedExcelToPdf", val ? 1 : 0);
        }

        public void SaveImagesPref(bool val)
        {
            if (IsImagesPolicyLocked) return;
            ConvertAttachedImagesToPdf = val;
            WriteUserDword("ConvertAttachedImagesToPdf", val ? 1 : 0);
        }

        private static bool ReadPolicyBool(string name, bool defaultVal, out bool isLocked)
        {
            int pol = ReadDword(Registry.LocalMachine, PolicySubKey, name, -1);
            if (pol >= 0)
            {
                isLocked = true;
                return pol != 0;
            }
            isLocked = false;
            int userVal = ReadDword(Registry.CurrentUser, AppSubKey, name, -1);
            if (userVal >= 0) return userVal != 0;
            int machVal = ReadDword(Registry.LocalMachine, AppSubKey, name, -1);
            if (machVal >= 0) return machVal != 0;
            return defaultVal;
        }

        private static int ReadDword(RegistryKey root, string subKey, string name, int fallback)
        {
            try
            {
                using (RegistryKey key = root.OpenSubKey(subKey, false))
                {
                    if (key == null) return fallback;
                    object raw = key.GetValue(name);
                    if (raw is int) return (int)raw;
                }
            }
            catch { }
            return fallback;
        }

        private static void WriteUserDword(string name, int val)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(AppSubKey))
                {
                    if (key != null) key.SetValue(name, val, RegistryValueKind.DWord);
                }
            }
            catch { }
        }
    }
}
