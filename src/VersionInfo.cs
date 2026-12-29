namespace OutlookBrowserDrag
{
    internal static class VersionInfo
    {
        public const string ProductName = "Drag-N-Go";
        public const string DisplayVersion = "1.3";
        public const string AssemblyVersionString = "1.3.0.0";
        public const string Developer = "Dave Charest";

        public const string GitHubOwner = "DCharest-Andover";
        public const string GitHubRepo = "Drag-N-Go";
        public const string RepoUrl = "https://github.com/DCharest-Andover/Drag-N-Go";
        public const string ReleasesPageUrl = "https://github.com/DCharest-Andover/Drag-N-Go/releases";
        public const string DefaultLatestReleaseApiUrl = "https://api.github.com/repos/DCharest-Andover/Drag-N-Go/releases/latest";

        public sealed class ReleaseEntry
        {
            public string VersionTitle { get; private set; }
            public string[] Bullets { get; private set; }

            public ReleaseEntry(string versionTitle, params string[] bullets)
            {
                VersionTitle = versionTitle;
                Bullets = bullets;
            }
        }

        public static ReleaseEntry[] GetChangelogEntries()
        {
            return new ReleaseEntry[]
            {
                new ReleaseEntry(
                    "Version 1.3  (Current Release)",
                    "Added three new optional PDF conversion checkboxes under Settings -> Export Options (all unchecked by default): Word docs (.doc, .docx, .rtf), Excel docs & CSVs (.xls, .xlsx, .xlsm, .xlsb, .csv), and attached images.",
                    "Attached image conversion supports iPhone HEIC/HEIF photos (with automatic EXIF upright rotation), WebP, multi-page TIFFs (every frame becomes a PDF page), GIF, PNG, JPG, and BMP — 100% locally via Windows Imaging Component.",
                    "Safe fallback: password-protected or unreadable attachments automatically keep their original file format instead of failing the drag.",
                    "Added GPO policy support for ConvertAttachedWordToPdf, ConvertAttachedExcelToPdf, and ConvertAttachedImagesToPdf."
                ),
                new ReleaseEntry(
                    "Version 1.2",
                    "Streamlined one-click updater: clicking Install warns that Outlook must close briefly, then automatically closes Settings and Classic Outlook, installs the update, and reopens Outlook.",
                    "Running Drag-N-Go-Setup.exe directly while Outlook is open now also offers to close and reopen Classic Outlook automatically.",
                    "Added Per-Monitor HiDPI scaling to the Setup and Update progress windows."
                ),
                new ReleaseEntry(
                    "Version 1.1",
                    "Combined Drag-N-Go toggle and Settings into a sleek single Split Button so the ribbon group stays compact on crowded work ribbons.",
                    "Assigned the Drag-N-Go icon directly to the ribbon group so narrow Outlook windows never show a generic placeholder circle when collapsed.",
                    "Fixed Per-Monitor HiDPI scaling in the Settings, About, and Changelog tabs so text never clips at 150%-200% scaling."
                ),
                new ReleaseEntry(
                    "Version 1.0",
                    "Added tabbed Settings window with Export Settings, About, Check for Updates (GitHub Releases), and Changelog.",
                    "Added option (enabled by default) to recursively convert attached .msg emails into native PDFs and extract their inner attachments.",
                    "Renamed local temp directory to %TEMP%\\Drag-N-Go and GPO policy path to HKLM\\SOFTWARE\\Policies\\Drag-N-Go.",
                    "Added versioned installer filenames (Drag-N-Go-Setup-v1.0.exe)."
                ),
                new ReleaseEntry(
                    "Version 0.4 Beta",
                    "Fixed Classic Outlook Version 2612+ auto-disable by setting Consent = 2 and Policies\\...\\Resiliency\\AddinList = \"1\".",
                    "Moved startup temp cleanup to a background thread so Outlook startup stays near 0 ms."
                ),
                new ReleaseEntry(
                    "Version 0.3 Beta",
                    "Added standalone single-file Windows installer with Windows Apps & Features uninstall integration.",
                    "Added silent IT/Intune deployment flags (/silent, /allusers, /uninstall, /interval=N)."
                ),
                new ReleaseEntry(
                    "Version 0.2 Beta",
                    "Added Drag-N-Go toggle button with top-left outbound mail icon and green active dot on the Classic Outlook Home and Message ribbons.",
                    "Added one-click Active / Paused toggle."
                ),
                new ReleaseEntry(
                    "Version 0.1 Beta",
                    "Initial Classic Outlook COM Add-in (IDTExtensibility2) supporting Main Inbox, Shared Mailboxes, Delegate folders, and pop-out windows.",
                    "Native Outlook/Word PDF export + binary attachment extraction into user-private %TEMP% with Windows CF_HDROP browser drop handoff.",
                    "Sysadmin-configurable periodic temp cleanup (default 30 min) plus startup/shutdown cleanup — 100% local."
                )
            };
        }
    }
}
