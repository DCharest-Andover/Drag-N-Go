<#
.SYNOPSIS
    Installs and registers the Drag-N-Go Classic Outlook COM Add-in.
.DESCRIPTION
    -Scope CurrentUser (default): Copies OutlookBrowserDrag.dll to %LOCALAPPDATA%\Drag-N-Go
      and registers per-user under HKCU (no Administrator rights required).
    -Scope Machine: Copies OutlookBrowserDrag.dll to C:\Program Files\Drag-N-Go
      and registers machine-wide under HKLM (run elevated; ideal for Intune / SCCM / GPO).
#>
param(
    [ValidateSet("CurrentUser", "Machine")]
    [string]$Scope = "CurrentUser",

    [ValidateSet("Release", "Debug")]
    [string]$Configuration = "Release",

    [string]$SourceDllPath = "",

    [int]$CleanupIntervalMinutes = 30,

    [switch]$EnableDiagnosticLog
)

$ErrorActionPreference = "Stop"

# Locate source DLL (either passed in, next to this script for portable installer, or in bin\Release)
if ([string]::IsNullOrWhiteSpace($SourceDllPath)) {
    $adjacentDll = Join-Path $PSScriptRoot "OutlookBrowserDrag.dll"
    if (Test-Path $adjacentDll) {
        $SourceDllPath = $adjacentDll
    } else {
        $projectRoot = Split-Path -Parent $PSScriptRoot
        $SourceDllPath = Join-Path $projectRoot "bin\$Configuration\OutlookBrowserDrag.dll"
        if (-not (Test-Path $SourceDllPath)) {
            $buildScript = Join-Path $PSScriptRoot "build.ps1"
            if (Test-Path $buildScript) {
                Write-Host "DLL not found; building first..." -ForegroundColor Yellow
                & $buildScript -Configuration $Configuration
            }
        }
    }
}

if (-not (Test-Path $SourceDllPath)) {
    throw "OutlookBrowserDrag.dll was not found at: $SourceDllPath"
}

$SourceDllPath = (Resolve-Path $SourceDllPath).Path

$clsid = "{7C5A8E41-3B19-4F2C-9E6D-2A8D1C4B7F10}"
$progId = "OutlookBrowserDrag.Connect"
$runtimeVersion = "v4.0.30319"

if ($Scope -eq "Machine") {
    $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator
    )
    if (-not $isAdmin) {
        throw "Machine-wide installation requires an elevated (Administrator) PowerShell prompt. Use CurrentUser install for non-admin testing."
    }

    $installDir = Join-Path $env:ProgramFiles "Drag-N-Go"
    $classesRoot = "HKLM:\SOFTWARE\Classes"
    $addinRoot = "HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\$progId"
    $configRoot = "HKLM:\SOFTWARE\Drag-N-Go"
} else {
    $installDir = Join-Path $env:LOCALAPPDATA "Drag-N-Go"
    $classesRoot = "HKCU:\Software\Classes"
    $addinRoot = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"
    $configRoot = "HKCU:\Software\Drag-N-Go"
}

# Warn if Outlook is currently running (DLL copy might be locked if upgrading in place)
$outlookProcs = Get-Process -Name "OUTLOOK" -ErrorAction SilentlyContinue
if ($outlookProcs) {
    Write-Host "Notice: Classic Outlook is currently running." -ForegroundColor Yellow
    Write-Host "If upgrading an existing install, close Classic Outlook first." -ForegroundColor Yellow
}

# Copy DLL to permanent install directory so the installer folder/zip can be safely deleted afterward
New-Item -Path $installDir -ItemType Directory -Force | Out-Null
$installedDllPath = Join-Path $installDir "OutlookBrowserDrag.dll"
if (-not [string]::Equals($SourceDllPath, $installedDllPath, [StringComparison]::OrdinalIgnoreCase)) {
    try {
        Copy-Item -Path $SourceDllPath -Destination $installedDllPath -Force
    } catch {
        throw "Could not overwrite $installedDllPath because Outlook is holding it open. Please close Classic Outlook completely and run the installer again."
    }
}

$codeBase = ([System.Uri]$installedDllPath).AbsoluteUri
$asmNameObj = [System.Reflection.AssemblyName]::GetAssemblyName($installedDllPath)
$assemblyFullName = $asmNameObj.FullName
$assemblyVersion = $asmNameObj.Version.ToString()

Write-Host "Installing Drag-N-Go ($Scope)..." -ForegroundColor Cyan
Write-Host "  Install Dir: $installDir"
Write-Host "  ProgId:      $progId"
Write-Host "  CLSID:       $clsid"

# 1. ProgId -> CLSID
New-Item -Path "$classesRoot\$progId" -Force | Out-Null
Set-ItemProperty -Path "$classesRoot\$progId" -Name "(Default)" -Value $progId
New-Item -Path "$classesRoot\$progId\CLSID" -Force | Out-Null
Set-ItemProperty -Path "$classesRoot\$progId\CLSID" -Name "(Default)" -Value $clsid

# 2. CLSID -> Managed .NET InprocServer32 (both 64-bit and 32-bit WOW6432Node views)
$clsidRoots = @("$classesRoot\CLSID\$clsid")
if ([Environment]::Is64BitOperatingSystem) {
    $clsidRoots += "$classesRoot\WOW6432Node\CLSID\$clsid"
}

foreach ($clsidPath in $clsidRoots) {
    New-Item -Path $clsidPath -Force | Out-Null
    Set-ItemProperty -Path $clsidPath -Name "(Default)" -Value $progId

    New-Item -Path "$clsidPath\ProgId" -Force | Out-Null
    Set-ItemProperty -Path "$clsidPath\ProgId" -Name "(Default)" -Value $progId

    New-Item -Path "$clsidPath\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}" -Force | Out-Null

    $inprocPath = "$clsidPath\InprocServer32"
    New-Item -Path $inprocPath -Force | Out-Null
    Set-ItemProperty -Path $inprocPath -Name "(Default)" -Value "mscoree.dll"
    Set-ItemProperty -Path $inprocPath -Name "ThreadingModel" -Value "Both"
    Set-ItemProperty -Path $inprocPath -Name "Class" -Value $progId
    Set-ItemProperty -Path $inprocPath -Name "Assembly" -Value $assemblyFullName
    Set-ItemProperty -Path $inprocPath -Name "RuntimeVersion" -Value $runtimeVersion
    Set-ItemProperty -Path $inprocPath -Name "CodeBase" -Value $codeBase

    $verPath = "$inprocPath\$assemblyVersion"
    New-Item -Path $verPath -Force | Out-Null
    Set-ItemProperty -Path $verPath -Name "Class" -Value $progId
    Set-ItemProperty -Path $verPath -Name "Assembly" -Value $assemblyFullName
    Set-ItemProperty -Path $verPath -Name "RuntimeVersion" -Value $runtimeVersion
    Set-ItemProperty -Path $verPath -Name "CodeBase" -Value $codeBase
}

# 3. Outlook COM Add-in registration (LoadBehavior = 3 -> Load at startup)
$addinRoots = @($addinRoot)
if ($Scope -eq "Machine" -and [Environment]::Is64BitOperatingSystem) {
    $addinRoots += "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins\$progId"
}

foreach ($ar in $addinRoots) {
    New-Item -Path $ar -Force | Out-Null
    Set-ItemProperty -Path $ar -Name "FriendlyName" -Value "Drag-N-Go"
    Set-ItemProperty -Path $ar -Name "Description" -Value "Drag Outlook emails and attachments directly into web browsers using local user temp files."
    Set-ItemProperty -Path $ar -Name "LoadBehavior" -Type DWord -Value 3
    Set-ItemProperty -Path $ar -Name "CommandLineSafe" -Type DWord -Value 0
    # Consent = 2 marks user consent so Outlook 2612+ does not force LoadBehavior back to 2
    Set-ItemProperty -Path $ar -Name "Consent" -Type DWord -Value 2
}

# 4. Prevent Outlook Resiliency from auto-disabling the add-in (Always Enable)
$doNotDisablePath = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
New-Item -Path $doNotDisablePath -Force | Out-Null
Set-ItemProperty -Path $doNotDisablePath -Name $progId -Type DWord -Value 1

$cuPolAddinListPath = "HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList"
New-Item -Path $cuPolAddinListPath -Force | Out-Null
Set-ItemProperty -Path $cuPolAddinListPath -Name $progId -Type String -Value "1"

if ($Scope -eq "Machine") {
    $polAddinListPath = "HKLM:\SOFTWARE\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList"
    New-Item -Path $polAddinListPath -Force | Out-Null
    Set-ItemProperty -Path $polAddinListPath -Name $progId -Type String -Value "1"
}

# 5. Default settings (HKLM\SOFTWARE\Policies\Drag-N-Go overrides if deployed by IT)
New-Item -Path $configRoot -Force | Out-Null
Set-ItemProperty -Path $configRoot -Name "CleanupIntervalMinutes" -Type DWord -Value $CleanupIntervalMinutes
Set-ItemProperty -Path $configRoot -Name "MaxFileAgeMinutes" -Type DWord -Value $CleanupIntervalMinutes
Set-ItemProperty -Path $configRoot -Name "ExportEmailAsPdf" -Type DWord -Value 1
Set-ItemProperty -Path $configRoot -Name "IncludeAttachments" -Type DWord -Value 1
Set-ItemProperty -Path $configRoot -Name "ExportEmailAsMsg" -Type DWord -Value 0
if ($null -eq (Get-ItemProperty -Path $configRoot -Name "ConvertAttachedMsgToPdf" -ErrorAction SilentlyContinue)) {
    Set-ItemProperty -Path $configRoot -Name "ConvertAttachedMsgToPdf" -Type DWord -Value 1
}
if ($null -eq (Get-ItemProperty -Path $configRoot -Name "ConvertAttachedWordToPdf" -ErrorAction SilentlyContinue)) {
    Set-ItemProperty -Path $configRoot -Name "ConvertAttachedWordToPdf" -Type DWord -Value 0
}
if ($null -eq (Get-ItemProperty -Path $configRoot -Name "ConvertAttachedExcelToPdf" -ErrorAction SilentlyContinue)) {
    Set-ItemProperty -Path $configRoot -Name "ConvertAttachedExcelToPdf" -Type DWord -Value 0
}
if ($null -eq (Get-ItemProperty -Path $configRoot -Name "ConvertAttachedImagesToPdf" -ErrorAction SilentlyContinue)) {
    Set-ItemProperty -Path $configRoot -Name "ConvertAttachedImagesToPdf" -Type DWord -Value 0
}
Set-ItemProperty -Path $configRoot -Name "EnableDiagnosticLog" -Type DWord -Value ([int][bool]$EnableDiagnosticLog)

Write-Host ""
Write-Host "Drag-N-Go installed successfully!" -ForegroundColor Green
Write-Host "Close Classic Outlook completely and reopen it." -ForegroundColor Yellow
Write-Host "You will see the 'Drag-N-Go' button on the right side of the Home ribbon."
