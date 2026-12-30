param(
    [switch]$BuildOnly,
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$srcDir = Join-Path $scriptDir "src"
$binDir = Join-Path $scriptDir "bin"
$installDir = Join-Path $env:LOCALAPPDATA "Drag-N-Go\Helper"
$installedExe = Join-Path $installDir "DragNGoHelper.exe"
$runKeyPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
$uninstallKeyPath = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\DragNGoLocalHelper"
$startMenuShortcut = Join-Path ([Environment]::GetFolderPath("Programs")) "Drag-N-Go Helper.lnk"

if ($Uninstall) {
    Get-Process -Name "DragNGoHelper" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 400
    Remove-ItemProperty -Path $runKeyPath -Name "DragNGoHelper" -ErrorAction SilentlyContinue
    Remove-Item -Path $startMenuShortcut -Force -ErrorAction SilentlyContinue
    Remove-Item -Path $uninstallKeyPath -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -Path $installDir -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "Drag-N-Go Local Helper uninstalled."
    exit 0
}

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
}
if (-not (Test-Path $csc)) {
    throw "Could not locate .NET Framework 4.x csc.exe"
}

New-Item -ItemType Directory -Force -Path $binDir | Out-Null
$outExe = Join-Path $binDir "DragNGoHelper.exe"

# Stop running helper if rebuilding/reinstalling
Get-Process -Name "DragNGoHelper" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 400

$csFiles = @(Get-ChildItem -Path $srcDir -Filter "*.cs" | Select-Object -ExpandProperty FullName)
$repoRoot = Split-Path -Parent $scriptDir
$wicConverter = Join-Path $repoRoot "src\ImageToPdfConverter.cs"
if (Test-Path $wicConverter) {
    $csFiles += $wicConverter
}
$icoPath = Join-Path $repoRoot "installer\DragNGo.ico"

$wpfDir = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF"
if (-not (Test-Path $wpfDir)) {
    $wpfDir = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\WPF"
}

$cscArgs = @(
    "/nologo",
    "/target:winexe",
    "/optimize+",
    "/out:$outExe",
    "/r:System.dll",
    "/r:System.Core.dll",
    "/r:Microsoft.CSharp.dll",
    "/r:System.Drawing.dll",
    "/r:System.Windows.Forms.dll",
    "/r:System.Web.Extensions.dll",
    "/r:System.Xaml.dll",
    "/r:$wpfDir\PresentationCore.dll",
    "/r:$wpfDir\WindowsBase.dll"
)
if (Test-Path $icoPath) {
    $cscArgs += "/win32icon:$icoPath"
}
$cscArgs += $csFiles

Write-Host "Compiling DragNGoHelper.exe..."
& $csc @cscArgs
if ($LASTEXITCODE -ne 0) {
    throw "csc.exe failed with exit code $LASTEXITCODE"
}

Write-Host "Built: $outExe ($((Get-Item $outExe).Length) bytes)"

if ($BuildOnly) {
    exit 0
}

New-Item -ItemType Directory -Force -Path $installDir | Out-Null
Copy-Item -Path $outExe -Destination $installedExe -Force

# Register auto-start on Windows sign-in
Set-ItemProperty -Path $runKeyPath -Name "DragNGoHelper" -Value "`"$installedExe`""

# Create Start Menu shortcut so users can easily restart it from Start if ever exited
try {
    $ws = New-Object -ComObject WScript.Shell
    $sc = $ws.CreateShortcut($startMenuShortcut)
    $sc.TargetPath = $installedExe
    $sc.WorkingDirectory = $installDir
    $sc.IconLocation = "$installedExe,0"
    $sc.Description = "Drag-N-Go Local Helper for New Outlook & Outlook on the Web"
    $sc.Save()
    Write-Host "Start Menu shortcut created: $startMenuShortcut"
} catch {
    Write-Warning "Could not create Start Menu shortcut: $($_.Exception.Message)"
}

# Register cleanly in Windows Apps & Features (per-user)
New-Item -Path $uninstallKeyPath -Force | Out-Null
Set-ItemProperty -Path $uninstallKeyPath -Name "DisplayName" -Value "Drag-N-Go Local Helper"
Set-ItemProperty -Path $uninstallKeyPath -Name "DisplayVersion" -Value "1.0"
Set-ItemProperty -Path $uninstallKeyPath -Name "Publisher" -Value "Dave Charest"
Set-ItemProperty -Path $uninstallKeyPath -Name "DisplayIcon" -Value $installedExe
Set-ItemProperty -Path $uninstallKeyPath -Name "InstallLocation" -Value $installDir
Set-ItemProperty -Path $uninstallKeyPath -Name "NoModify" -Value 1 -Type DWord
Set-ItemProperty -Path $uninstallKeyPath -Name "NoRepair" -Value 1 -Type DWord
$uninstallCmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command `"Stop-Process -Name DragNGoHelper -Force -ErrorAction SilentlyContinue; Remove-ItemProperty -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name DragNGoHelper -ErrorAction SilentlyContinue; Remove-Item -Path '$startMenuShortcut' -Force -ErrorAction SilentlyContinue; Remove-Item -Path '$installDir' -Recurse -Force -ErrorAction SilentlyContinue; Remove-Item -Path '$uninstallKeyPath' -Recurse -Force -ErrorAction SilentlyContinue`""
Set-ItemProperty -Path $uninstallKeyPath -Name "UninstallString" -Value $uninstallCmd

Write-Host "Installed to: $installedExe"
Start-Process -FilePath $installedExe
Start-Sleep -Milliseconds 800

try {
    $health = Invoke-WebRequest -Uri "http://127.0.0.1:47291/health" -UseBasicParsing -TimeoutSec 5
    Write-Host "Helper health check -> HTTP $($health.StatusCode): $($health.Content)"
} catch {
    throw "Helper started but health check failed: $($_.Exception.Message)"
}
