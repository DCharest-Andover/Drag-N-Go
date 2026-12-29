<#
.SYNOPSIS
    Unregisters Drag-N-Go from Classic Outlook, removes installed DLL, and cleans up temp files.
#>
param(
    [ValidateSet("CurrentUser", "Machine")]
    [string]$Scope = "CurrentUser"
)

$ErrorActionPreference = "Stop"

$clsid = "{7C5A8E41-3B19-4F2C-9E6D-2A8D1C4B7F10}"
$progId = "OutlookBrowserDrag.Connect"

if ($Scope -eq "Machine") {
    $installDir = Join-Path $env:ProgramFiles "Drag-N-Go"
    $paths = @(
        "HKLM:\SOFTWARE\Classes\$progId",
        "HKLM:\SOFTWARE\Classes\CLSID\$clsid",
        "HKLM:\SOFTWARE\Classes\WOW6432Node\CLSID\$clsid",
        "HKLM:\SOFTWARE\Microsoft\Office\Outlook\Addins\$progId",
        "HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins\$progId",
        "HKLM:\SOFTWARE\Drag-N-Go",
        "HKLM:\SOFTWARE\OutlookBrowserDrag"
    )
} else {
    $installDir = Join-Path $env:LOCALAPPDATA "Drag-N-Go"
    $paths = @(
        "HKCU:\Software\Classes\$progId",
        "HKCU:\Software\Classes\CLSID\$clsid",
        "HKCU:\Software\Classes\WOW6432Node\CLSID\$clsid",
        "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId",
        "HKCU:\Software\Drag-N-Go",
        "HKCU:\Software\OutlookBrowserDrag"
    )
}

foreach ($p in $paths) {
    if (Test-Path $p) {
        Remove-Item -Path $p -Recurse -Force
        Write-Host "Removed $p"
    }
}

$doNotDisablePath = "HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency\DoNotDisableAddinList"
if (Test-Path $doNotDisablePath) {
    Remove-ItemProperty -Path $doNotDisablePath -Name $progId -ErrorAction SilentlyContinue
}
$cuPolAddinListPath = "HKCU:\Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList"
if (Test-Path $cuPolAddinListPath) {
    Remove-ItemProperty -Path $cuPolAddinListPath -Name $progId -ErrorAction SilentlyContinue
}

if (Test-Path $installDir) {
    try {
        Remove-Item -Path $installDir -Recurse -Force
        Write-Host "Removed installed files: $installDir"
    } catch {
        Write-Host "Note: Close Classic Outlook and manually delete $installDir if still locked." -ForegroundColor Yellow
    }
}

foreach ($folderName in @("Drag-N-Go", "OutlookBrowserDrag")) {
    $tempDir = Join-Path $env:TEMP $folderName
    if (Test-Path $tempDir) {
        Remove-Item -Path $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        Write-Host "Cleaned temp folder: $tempDir"
    }
}

Write-Host "Uninstalled Drag-N-Go ($Scope). Restart Outlook if it was running." -ForegroundColor Green
