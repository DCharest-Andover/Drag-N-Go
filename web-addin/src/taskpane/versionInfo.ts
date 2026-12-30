export interface ReleaseEntry {
  versionTitle: string;
  bullets: string[];
}

export const VERSION_INFO = {
  productName: "Drag-N-Go",
  subtitle: "Outlook Web & New Outlook Add-in",
  displayVersion: "1.0",
  developer: "Dave Charest",
  repoUrl: "https://github.com/DCharest-Andover/Drag-N-Go",
  releasesUrl: "https://github.com/DCharest-Andover/Drag-N-Go/releases",
  privacySummary:
    "100% local in-browser processing — no Microsoft Graph API, no backend server, and no email data ever leaves your computer.",
} as const;

export const CHANGELOG_ENTRIES: ReleaseEntry[] = [
  {
    versionTitle: "Version 1.0  (Current Release)",
    bullets: [
      "Companion Web Add-in for New Outlook, Outlook on the Web, and Classic Outlook — including Shared Mailboxes.",
      "Single-click Drag-N-Go button (no dropdown): pops the Windows Drag Window above the clock when the Local Helper is installed, or automatically opens the browser saver window with Settings when no helper is present.",
      "Browser fallback saves the email PDF and all attachments directly into automatic <Email Subject> subfolders (no ZIP files, no date prefixes, normal spaces preserved).",
      "Export Option — Attached emails (.msg, .eml) to PDF with recursive inner attachment extraction (enabled by default).",
      "Export Option — Attached Word docs (.docx, .rtf, .doc) to PDF (unchecked by default).",
      "Export Option — Attached Excel & CSV docs (.xlsx, .xls, .xlsm, .xlsb, .csv) to PDF (unchecked by default).",
      "Export Option — Attached images (HEIC, JPG, PNG, GIF, multi-page TIFF, WebP, BMP) to PDF with automatic upright orientation (unchecked by default).",
      "Safe fallback: password-protected or unreadable attachments automatically keep their original file format.",
    ],
  },
];
