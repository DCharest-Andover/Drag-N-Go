$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Split-Path -Parent $scriptDir
$helperExe = Join-Path $scriptDir "bin\DragNGoHelper.exe"
$setupCs = Join-Path $scriptDir "installer\HelperSetupProgram.cs"
$icoPath = Join-Path $repoRoot "installer\DragNGo.ico"
$outSetupExe = Join-Path $repoRoot "Drag-N-Go-Helper-Setup-v1.0.exe"

# 1. Build fresh DragNGoHelper.exe first
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $scriptDir "build-and-install.ps1") -BuildOnly
if ($LASTEXITCODE -ne 0) {
    throw "Failed to build DragNGoHelper.exe"
}

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
}

$cscArgs = @(
    "/nologo",
    "/target:winexe",
    "/optimize+",
    "/out:$outSetupExe",
    "/r:System.dll",
    "/r:System.Core.dll",
    "/r:Microsoft.CSharp.dll",
    "/r:System.Drawing.dll",
    "/r:System.Windows.Forms.dll",
    "/resource:$helperExe,DragNGoHelper.exe"
)
if (Test-Path $icoPath) {
    $cscArgs += "/win32icon:$icoPath"
}
$cscArgs += $setupCs

Write-Host "Packaging standalone Drag-N-Go-Helper-Setup-v1.0.exe..."
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) {
    throw "csc.exe failed packaging installer (exit $LASTEXITCODE)"
}

Write-Host "Built standalone installer: $outSetupExe ($((Get-Item $outSetupExe).Length) bytes)"
