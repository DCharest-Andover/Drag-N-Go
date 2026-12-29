# Drag-N-Go (Classic Outlook Add-in)

**Developer:** Dave Charest  
**Repository:** https://github.com/DCharest-Andover/Drag-N-Go  
**Current Version:** 1.3

A lightweight, 100% local **Classic Outlook (Windows) COM Add-in** that lets users drag emails or attachments directly from Classic Outlook (including **Shared Mailboxes**, Delegate folders, and pop-out email windows) into Chrome, Edge, Firefox, or any web portal upload box.

## Features
- **Seamless Drag-and-Drop to Browsers:** Detects when a drag leaves Classic Outlook, exports emails to native Outlook/Word PDFs + original binary attachments into user-private `%TEMP%\Drag-N-Go`, and hands off standard Windows `CF_HDROP` file pointers so browsers accept the drop natively.
- **Clean Ribbon Integration:** Adds a compact **Drag-N-Go** Split Button (Active/Paused toggle + Settings menu) to the right side of the Classic Outlook **Home** and **Message** ribbons.
- **Optional Attachment PDF Conversion:** Per-type checkboxes in **Settings → Export Options** to convert attached `.msg` emails (checked by default), Word docs (`.doc`, `.docx`, `.rtf`), Excel workbooks & CSVs (`.xls`, `.xlsx`, `.xlsm`, `.xlsb`, `.csv`), and images (including iPhone `.heic`/`.heif` with EXIF auto-rotation, `.webp`, multi-page `.tif`/`.tiff`, `.gif`, `.png`, `.jpg`, `.bmp`) into PDFs — with automatic fallback to the original file on any error.
- **Automatic Local Cleanup:** Cleans temp files on a sysadmin-configurable interval (**default: 30 minutes**) and on Outlook startup/shutdown. **Zero email data ever leaves the user's computer.**
- **Seamless One-Click Updates:** User-triggered **Check for Updates** in **Settings → About** checks GitHub Releases, closes Classic Outlook automatically on confirmation, installs the update, and reopens Outlook.

## Building From Source (No Visual Studio Required)
Uses Windows' built-in `.NET Framework 4.8` `MSBuild.exe` and `csc.exe`:

```powershell
# Build standalone single-file Drag-N-Go-Setup-v1.3.exe
powershell -ExecutionPolicy Bypass -File .\scripts\build-exe-installer.ps1

# Build portable ZIP package (optional)
powershell -ExecutionPolicy Bypass -File .\scripts\package-installer.ps1
```

## Publishing a New Release on GitHub
1. Bump `DisplayVersion` and add the new release notes in `src\VersionInfo.cs` (and `Version` in `installer\SetupProgram.cs`).
2. Run `.\scripts\build-exe-installer.ps1` to generate `Drag-N-Go-Setup-vX.X.exe`.
3. Commit and push your source changes to `main`.
4. On GitHub (**Releases → Draft a new release**), create tag `vX.X`, paste the changelog, attach `Drag-N-Go-Setup-vX.X.exe`, and click **Publish release**. Users clicking **Check for Updates** will automatically detect and download it.

## Enterprise / Sysadmin Deployment (Intune / SCCM / GPO)
- **Silent per-user install:** `Drag-N-Go-Setup-v1.3.exe /silent`
- **Silent machine-wide install (elevated):** `Drag-N-Go-Setup-v1.3.exe /silent /allusers`
- **Silent uninstall:** `Drag-N-Go-Setup-v1.3.exe /uninstall /silent` *(add `/allusers` for machine installs)*
- **GPO Policy Template:** See `scripts\sysadmin-policy-example.reg` (`HKLM\SOFTWARE\Policies\Drag-N-Go`).
