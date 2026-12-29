<#
.SYNOPSIS
    Builds OutlookBrowserDrag.dll using Windows' built-in .NET Framework 4.8 MSBuild.
    Requires no Visual Studio or .NET SDK installation.
#>
param(
    [ValidateSet("Release", "Debug")]
    [string]$Configuration = "Release"
)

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

Write-Host "Building OutlookBrowserDrag ($Configuration) using $msbuild..." -ForegroundColor Cyan
& $msbuild $csproj "/p:Configuration=$Configuration" "/p:Platform=AnyCPU" "/t:Rebuild" "/v:minimal" "/nologo"
if ($LASTEXITCODE -ne 0) {
    throw "MSBuild failed with exit code $LASTEXITCODE."
}

$dllPath = Join-Path $projectRoot "bin\$Configuration\OutlookBrowserDrag.dll"
if (-not (Test-Path $dllPath)) {
    throw "Expected output DLL not found at $dllPath"
}

Write-Host "Build succeeded: $dllPath" -ForegroundColor Green
