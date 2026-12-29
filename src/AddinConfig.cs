using System;
using Microsoft.Win32;

namespace OutlookBrowserDrag
{
    /// <summary>
    /// Reads sysadmin/user settings from Windows Registry with GPO policy precedence:
    ///   1. HKLM\SOFTWARE\Policies\Drag-N-Go           (Sysadmin GPO / Intune enforced)
    ///   2. HKLM\SOFTWARE\Policies\OutlookBrowserDrag  (Legacy policy path fallback)
    ///   3. HKLM\SOFTWARE\Drag-N-Go                    (Machine-wide default)
    ///   4. HKCU\SOFTWARE\Drag-N-Go                    (Per-user override)
    ///   5. HKCU\SOFTWARE\OutlookBrowserDrag           (Legacy user fallback)
    ///   6. Built-in defaults
    /// </summary>
    internal sealed class AddinConfig
    {
        private const string PolicySubKey = @"SOFTWARE\Policies\Drag-N-Go";
        private const string LegacyPolicySubKey = @"SOFTWARE\Policies\OutlookBrowserDrag";
        private const string AppSubKey = @"SOFTWARE\Drag-N-Go";
        private const string LegacyAppSubKey = @"SOFTWARE\OutlookBrowserDrag";

        public int CleanupIntervalMinutes { get; private set; }
        public int MaxFileAgeMinutes { get; private set; }
        public bool CleanupOnStartup { get; private set; }
        public bool CleanupOnShutdown { get; private set; }
        public int ShutdownMinAgeMinutes { get; private set; }
        public bool ExportEmailAsPdf { get; private set; }
        public bool IncludeAttachments { get; private set; }
        public bool ExportEmailAsMsg { get; private set; }

        public bool ConvertAttachedMsgToPdf { get; set; }
        public bool IsConvertAttachedMsgPolicyLocked { get; private set; }

        public bool ConvertAttachedWordToPdf { get; set; }
        public bool IsConvertAttachedWordPolicyLocked { get; private set; }

        public bool ConvertAttachedExcelToPdf { get; set; }
        public bool IsConvertAttachedExcelPolicyLocked { get; private set; }

        public bool ConvertAttachedImagesToPdf { get; set; }
        public bool IsConvertAttachedImagesPolicyLocked { get; private set; }

        public int MaxAttachedMsgDepth { get; private set; }
        public bool DisableUpdateCheck { get; private set; }
        public bool EnableDiagnosticLog { get; private set; }

        public AddinConfig()
        {
            CleanupIntervalMinutes = 30;
            MaxFileAgeMinutes = 30;
            CleanupOnStartup = true;
            CleanupOnShutdown = true;
            ShutdownMinAgeMinutes = 0;
            ExportEmailAsPdf = true;
            IncludeAttachments = true;
            ExportEmailAsMsg = false;

            ConvertAttachedMsgToPdf = true;
            IsConvertAttachedMsgPolicyLocked = false;

            ConvertAttachedWordToPdf = false;
            IsConvertAttachedWordPolicyLocked = false;

            ConvertAttachedExcelToPdf = false;
            IsConvertAttachedExcelPolicyLocked = false;

            ConvertAttachedImagesToPdf = false;
            IsConvertAttachedImagesPolicyLocked = false;

            MaxAttachedMsgDepth = 4;
            DisableUpdateCheck = false;
            EnableDiagnosticLog = false;
        }

        public static AddinConfig Load()
        {
            AddinConfig cfg = new AddinConfig();

            int interval = ReadDword("CleanupIntervalMinutes", 30);
            if (interval < 1) interval = 1;
            if (interval > 1440) interval = 1440;
            cfg.CleanupIntervalMinutes = interval;

            int maxAge = ReadDword("MaxFileAgeMinutes", interval);
            if (maxAge < 1) maxAge = 1;
            if (maxAge > 10080) maxAge = 10080;
            cfg.MaxFileAgeMinutes = maxAge;

            cfg.CleanupOnStartup = ReadDword("CleanupOnStartup", 1) != 0;
            cfg.CleanupOnShutdown = ReadDword("CleanupOnShutdown", 1) != 0;

            int shutdownAge = ReadDword("ShutdownMinAgeMinutes", 0);
            if (shutdownAge < 0) shutdownAge = 0;
            cfg.ShutdownMinAgeMinutes = shutdownAge;

            cfg.ExportEmailAsPdf = ReadDword("ExportEmailAsPdf", 1) != 0;
            cfg.IncludeAttachments = ReadDword("IncludeAttachments", 1) != 0;
            cfg.ExportEmailAsMsg = ReadDword("ExportEmailAsMsg", 0) != 0;

            bool locked;
            cfg.ConvertAttachedMsgToPdf = ReadPolicyAwareBool("ConvertAttachedMsgToPdf", true, out locked);
            cfg.IsConvertAttachedMsgPolicyLocked = locked;

            cfg.ConvertAttachedWordToPdf = ReadPolicyAwareBool("ConvertAttachedWordToPdf", false, out locked);
            cfg.IsConvertAttachedWordPolicyLocked = locked;

            cfg.ConvertAttachedExcelToPdf = ReadPolicyAwareBool("ConvertAttachedExcelToPdf", false, out locked);
            cfg.IsConvertAttachedExcelPolicyLocked = locked;

            cfg.ConvertAttachedImagesToPdf = ReadPolicyAwareBool("ConvertAttachedImagesToPdf", false, out locked);
            cfg.IsConvertAttachedImagesPolicyLocked = locked;

            int depth = ReadDword("MaxAttachedMsgDepth", 4);
            if (depth < 1) depth = 1;
            if (depth > 8) depth = 8;
            cfg.MaxAttachedMsgDepth = depth;

            cfg.DisableUpdateCheck = ReadDword("DisableUpdateCheck", 0) != 0;
            cfg.EnableDiagnosticLog = ReadDword("EnableDiagnosticLog", 0) != 0;

            if (!cfg.ExportEmailAsPdf && !cfg.ExportEmailAsMsg)
            {
                cfg.ExportEmailAsPdf = true;
            }

            return cfg;
        }

        public void SaveConvertAttachedMsgPreference(bool enabled)
        {
            if (IsConvertAttachedMsgPolicyLocked) return;
            ConvertAttachedMsgToPdf = enabled;
            WriteUserDword("ConvertAttachedMsgToPdf", enabled ? 1 : 0);
        }

        public void SaveConvertAttachedWordPreference(bool enabled)
        {
            if (IsConvertAttachedWordPolicyLocked) return;
            ConvertAttachedWordToPdf = enabled;
            WriteUserDword("ConvertAttachedWordToPdf", enabled ? 1 : 0);
        }

        public void SaveConvertAttachedExcelPreference(bool enabled)
        {
            if (IsConvertAttachedExcelPolicyLocked) return;
            ConvertAttachedExcelToPdf = enabled;
            WriteUserDword("ConvertAttachedExcelToPdf", enabled ? 1 : 0);
        }

        public void SaveConvertAttachedImagesPreference(bool enabled)
        {
            if (IsConvertAttachedImagesPolicyLocked) return;
            ConvertAttachedImagesToPdf = enabled;
            WriteUserDword("ConvertAttachedImagesToPdf", enabled ? 1 : 0);
        }

        private static bool ReadPolicyAwareBool(string valueName, bool defaultValue, out bool isPolicyLocked)
        {
            int? policyVal = ReadPolicyDword(valueName);
            if (policyVal.HasValue)
            {
                isPolicyLocked = true;
                return policyVal.Value != 0;
            }
            isPolicyLocked = false;
            return ReadDword(valueName, defaultValue ? 1 : 0) != 0;
        }

        private static void WriteUserDword(string valueName, int value)
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(AppSubKey))
                {
                    if (key != null)
                    {
                        key.SetValue(valueName, value, RegistryValueKind.DWord);
                    }
                }
            }
            catch
            {
                // Ignore registry write restrictions
            }
        }

        private static int? ReadPolicyDword(string valueName)
        {
            int? val = TryReadDword(Registry.LocalMachine, PolicySubKey, valueName);
            if (val.HasValue) return val;
            return TryReadDword(Registry.LocalMachine, LegacyPolicySubKey, valueName);
        }

        private static int ReadDword(string valueName, int defaultValue)
        {
            int? val;

            val = TryReadDword(Registry.LocalMachine, PolicySubKey, valueName);
            if (val.HasValue) return val.Value;

            val = TryReadDword(Registry.LocalMachine, LegacyPolicySubKey, valueName);
            if (val.HasValue) return val.Value;

            val = TryReadDword(Registry.LocalMachine, AppSubKey, valueName);
            if (val.HasValue) return val.Value;

            val = TryReadDword(Registry.LocalMachine, LegacyAppSubKey, valueName);
            if (val.HasValue) return val.Value;

            val = TryReadDword(Registry.CurrentUser, AppSubKey, valueName);
            if (val.HasValue) return val.Value;

            val = TryReadDword(Registry.CurrentUser, LegacyAppSubKey, valueName);
            if (val.HasValue) return val.Value;

            return defaultValue;
        }

        private static int? TryReadDword(RegistryKey root, string subKeyPath, string valueName)
        {
            try
            {
                using (RegistryKey key = root.OpenSubKey(subKeyPath, false))
                {
                    if (key == null) return null;
                    object raw = key.GetValue(valueName);
                    if (raw == null) return null;
                    return Convert.ToInt32(raw);
                }
            }
            catch
            {
                return null;
            }
        }
    }
}
