<#
.SYNOPSIS
    Builds Release OutlookBrowserDrag.dll, renders the Option 1 ("Mail Out — Top-Left")
    Windows .ico file, and compiles a single-file native Windows installer:
      Drag-N-Go-Setup.exe
#>
$ErrorActionPreference = "Stop"

$projectRoot = Split-Path -Parent $PSScriptRoot
$csproj = Join-Path $projectRoot "OutlookBrowserDrag.csproj"

$msbuild = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe"
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $msbuild)) { $msbuild = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\MSBuild.exe" }
if (-not (Test-Path $csc)) { $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe" }

# 1. Build OutlookBrowserDrag.dll cleanly into isolated bin\Package\
Write-Host "Step 1/3: Building OutlookBrowserDrag.dll..." -ForegroundColor Cyan
& $msbuild $csproj "/p:Configuration=Release" "/p:Platform=AnyCPU" "/p:OutputPath=bin\Package\" "/t:Rebuild" "/v:minimal" "/nologo"
if ($LASTEXITCODE -ne 0) { throw "MSBuild failed with exit code $LASTEXITCODE." }

$dllPath = Join-Path $projectRoot "bin\Package\OutlookBrowserDrag.dll"
if (-not (Test-Path $dllPath)) { throw "Compiled DLL not found at $dllPath" }

# 2. Generate PNG-compressed multi-resolution DragNGo.ico directly from RibbonIconRenderer (Option 1 Top-Left)
Write-Host "Step 2/3: Generating DragNGo.ico from Option 1 renderer..." -ForegroundColor Cyan
Add-Type -AssemblyName System.Drawing
$asm = [System.Reflection.Assembly]::LoadFrom($dllPath)
$rendererType = $asm.GetType("OutlookBrowserDrag.RibbonIconRenderer")
$renderMethod = $rendererType.GetMethod("RenderMailOutTopLeftBitmap", [System.Reflection.BindingFlags]"Public,Static")

$sizes = @(16, 32, 48, 64)
$pngBlobs = New-Object System.Collections.Generic.List[byte[]]
foreach ($sz in $sizes) {
    $bmp = $renderMethod.Invoke($null, @([int]$sz, [bool]$true))
    $ms = New-Object System.IO.MemoryStream
    $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngBlobs.Add($ms.ToArray())
    $ms.Dispose()
    $bmp.Dispose()
}

$icoPath = Join-Path $projectRoot "installer\DragNGo.ico"
$fs = [System.IO.File]::Open($icoPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
$bw = New-Object System.IO.BinaryWriter($fs)
# ICONDIR header (6 bytes)
$bw.Write([UInt16]0)               # Reserved
$bw.Write([UInt16]1)               # Type: 1 = ICO
$bw.Write([UInt16]$sizes.Count)    # Count

$offset = 6 + (16 * $sizes.Count)
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $sz = $sizes[$i]
    $blob = $pngBlobs[$i]
    $dimByte = [byte]0
    if ($sz -lt 256) { $dimByte = [byte]$sz }
    $bw.Write($dimByte)
    $bw.Write($dimByte)
    $bw.Write([byte]0)             # Color count
    $bw.Write([byte]0)             # Reserved
    $bw.Write([UInt16]1)           # Color planes
    $bw.Write([UInt16]32)          # Bits per pixel
    $bw.Write([UInt32]$blob.Length)
    $bw.Write([UInt32]$offset)
    $offset += $blob.Length
}
foreach ($blob in $pngBlobs) {
    $bw.Write($blob)
}
$bw.Dispose()
$fs.Dispose()

# 3. Compile standalone Drag-N-Go-Setup-v<Version>.exe with OutlookBrowserDrag.dll embedded as a resource
$verType = $asm.GetType("OutlookBrowserDrag.VersionInfo")
$displayVersion = $verType.GetField("DisplayVersion").GetValue($null)
if ([string]::IsNullOrWhiteSpace($displayVersion)) { $displayVersion = "1.0" }

Write-Host "Step 3/3: Compiling standalone Drag-N-Go-Setup-v$displayVersion.exe..." -ForegroundColor Cyan
$setupSrc = Join-Path $projectRoot "installer\SetupProgram.cs"
$setupExe = Join-Path $projectRoot ("Drag-N-Go-Setup-v{0}.exe" -f $displayVersion)

# Remove unversioned legacy installer exe if present so only versioned releases exist
$legacyExe = Join-Path $projectRoot "Drag-N-Go-Setup.exe"
if (Test-Path $legacyExe) { Remove-Item -Path $legacyExe -Force -ErrorAction SilentlyContinue }

& $csc /nologo /target:winexe /platform:anycpu /optimize+ `
    "/out:$setupExe" `
    "/win32icon:$icoPath" `
    "/resource:$dllPath,OutlookBrowserDrag.dll" `
    /reference:System.dll `
    /reference:System.Drawing.dll `
    /reference:System.Windows.Forms.dll `
    "$setupSrc"

if ($LASTEXITCODE -ne 0) {
    throw "csc.exe failed to compile Drag-N-Go-Setup-v$displayVersion.exe (exit code $LASTEXITCODE)."
}

$exeInfo = Get-Item $setupExe
Write-Host ""
Write-Host "Standalone installer built successfully!" -ForegroundColor Green
Write-Host ("  EXE:  {0} ({1:N1} KB)" -f $exeInfo.FullName, ($exeInfo.Length / 1KB))
