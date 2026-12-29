<#
.SYNOPSIS
    Builds Release OutlookBrowserDrag.dll into an isolated output folder (so a running Outlook
    holding an older bin\Release copy won't block packaging) and creates a portable work-computer
    installer folder + ZIP archive (Drag-N-Go-Installer.zip).
#>
$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $PSScriptRoot
$csproj = Join-Path $projectRoot "OutlookBrowserDrag.csproj"

$msbuild = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe"
if (-not (Test-Path $msbuild)) {
    $msbuild = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\MSBuild.exe"
}
if (-not (Test-Path $msbuild)) {
    throw "Built-in .NET Framework 4.x MSBuild.exe was not found."
}

$stageOut = "bin\Package\"
Write-Host "Building Drag-N-Go (Release) into $stageOut..." -ForegroundColor Cyan
& $msbuild $csproj "/p:Configuration=Release" "/p:Platform=AnyCPU" "/p:OutputPath=$stageOut" "/t:Rebuild" "/v:minimal" "/nologo"
if ($LASTEXITCODE -ne 0) {
    throw "MSBuild failed with exit code $LASTEXITCODE."
}

$dllSource = Join-Path $projectRoot "bin\Package\OutlookBrowserDrag.dll"
if (-not (Test-Path $dllSource)) {
    throw "Expected compiled DLL not found at $dllSource"
}

# Also update bin\Release\OutlookBrowserDrag.dll when not locked by a running Outlook instance
$releaseDll = Join-Path $projectRoot "bin\Release\OutlookBrowserDrag.dll"
try {
    New-Item -Path (Split-Path -Parent $releaseDll) -ItemType Directory -Force | Out-Null
    Copy-Item -Path $dllSource -Destination $releaseDll -Force -ErrorAction Stop
} catch {
    Write-Host "Note: bin\Release\OutlookBrowserDrag.dll is currently loaded by Outlook; packaged fresh DLL from bin\Package\." -ForegroundColor Yellow
}

# Read DisplayVersion directly from compiled VersionInfo
$verAsm = [System.Reflection.Assembly]::LoadFrom($dllSource)
$displayVersion = $verAsm.GetType("OutlookBrowserDrag.VersionInfo").GetField("DisplayVersion").GetValue($null)
if ([string]::IsNullOrWhiteSpace($displayVersion)) { $displayVersion = "1.0" }

$distRoot = Join-Path $projectRoot "dist-installer"
$pkgDir = Join-Path $distRoot ("Drag-N-Go-Installer-v{0}" -f $displayVersion)
$zipPath = Join-Path $projectRoot ("Drag-N-Go-Installer-v{0}.zip" -f $displayVersion)

# Clean up unversioned legacy ZIP/folder if present
$legacyZip = Join-Path $projectRoot "Drag-N-Go-Installer.zip"
if (Test-Path $legacyZip) { Remove-Item -Path $legacyZip -Force -ErrorAction SilentlyContinue }
$legacyPkg = Join-Path $distRoot "Drag-N-Go-Installer"
if (Test-Path $legacyPkg) { Remove-Item -Path $legacyPkg -Recurse -Force -ErrorAction SilentlyContinue }

if (Test-Path $pkgDir) { Remove-Item -Path $pkgDir -Recurse -Force }
if (Test-Path $zipPath) { Remove-Item -Path $zipPath -Force }
New-Item -Path $pkgDir -ItemType Directory -Force | Out-Null

# Copy compiled DLL and scripts
Copy-Item -Path $dllSource -Destination (Join-Path $pkgDir "OutlookBrowserDrag.dll") -Force
Copy-Item -Path (Join-Path $PSScriptRoot "install.ps1") -Destination (Join-Path $pkgDir "install.ps1") -Force
Copy-Item -Path (Join-Path $PSScriptRoot "uninstall.ps1") -Destination (Join-Path $pkgDir "uninstall.ps1") -Force
Copy-Item -Path (Join-Path $PSScriptRoot "sysadmin-policy-example.reg") -Destination (Join-Path $pkgDir "sysadmin-policy-example.reg") -Force

# 1. Double-click per-user installer (NO admin required — works on locked-down work PCs!)
$installCmd = @'
@echo off
setlocal
title Install Drag-N-Go for Classic Outlook
echo ============================================================
echo   Drag-N-Go - Classic Outlook Add-in Installer (Current User)
echo ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -Scope CurrentUser
if errorlevel 1 (
    echo.
    echo Installation encountered an error. See message above.
)
echo.
pause
'@
Set-Content -Path (Join-Path $pkgDir "Install Drag-N-Go.cmd") -Value $installCmd -Encoding ASCII

# 2. Double-click uninstaller
$uninstallCmd = @'
@echo off
setlocal
title Uninstall Drag-N-Go for Classic Outlook
echo ============================================================
echo   Drag-N-Go - Uninstaller (Current User)
echo ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall.ps1" -Scope CurrentUser
echo.
pause
'@
Set-Content -Path (Join-Path $pkgDir "Uninstall Drag-N-Go.cmd") -Value $uninstallCmd -Encoding ASCII

# 3. Optional elevated machine-wide IT installer
$installMachineCmd = @'
@echo off
setlocal
title Install Drag-N-Go (All Users - Admin)
echo ============================================================
echo   Drag-N-Go - All Users Machine Installer (Run as Admin)
echo ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -Scope Machine
if errorlevel 1 (
    echo.
    echo Right-click this file and choose "Run as administrator".
)
echo.
pause
'@
Set-Content -Path (Join-Path $pkgDir "Install-AllUsers-Admin.cmd") -Value $installMachineCmd -Encoding ASCII

# 4. Short plain-text README inside the installer zip
$readmeTxt = @'
Drag-N-Go for Classic Outlook (Windows)
=======================================

HOW TO INSTALL (No Admin Rights Needed)
1. Unzip this entire folder to any temporary folder on your work PC.
2. Close Classic Outlook completely.
3. Double-click "Install Drag-N-Go.cmd".
   (Copies Drag-N-Go to %LOCALAPPDATA%\Drag-N-Go and registers it for your user.)
4. Reopen Classic Outlook.
   Look for the "Drag-N-Go" button on the far right side of the Home ribbon.

HOW TO USE
- While "Drag-N-Go" shows the green active dot, drag any email (from your main
  inbox or any Shared Mailbox) or attachment straight out of Outlook and drop
  it into Chrome, Edge, Firefox, or any web portal upload box.
- Click the "Drag-N-Go" ribbon button anytime to pause or resume.
- Use the "Convert .msg" checkbox next to it to choose whether attached .msg
  emails are also converted to PDF (with their inner attachments extracted).

PRIVACY & CLEANUP
- 100% local: zero data leaves your computer.
- Temp files are saved under your private %TEMP%\Drag-N-Go folder and
  automatically cleaned every 30 minutes (sysadmin configurable via Registry/GPO)
  and when Outlook starts or closes.

HOW TO UNINSTALL
- Close Classic Outlook and double-click "Uninstall Drag-N-Go.cmd".

FOR IT / SYSADMINS
- Right-click "Install-AllUsers-Admin.cmd" -> Run as administrator to install
  machine-wide to C:\Program Files\Drag-N-Go.
- See "sysadmin-policy-example.reg" for GPO/Intune policy keys under:
  HKLM\SOFTWARE\Policies\Drag-N-Go
'@
Set-Content -Path (Join-Path $pkgDir "README.txt") -Value $readmeTxt -Encoding UTF8

# Create portable ZIP archive
Compress-Archive -Path "$pkgDir\*" -DestinationPath $zipPath -Force

Write-Host ""
Write-Host "Portable installer created:" -ForegroundColor Green
Write-Host "  Folder: $pkgDir"
Write-Host "  ZIP:    $zipPath"
