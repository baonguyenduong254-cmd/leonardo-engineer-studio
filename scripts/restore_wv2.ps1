$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$wv2Dir = Join-Path $root "deps\wv2"
$coreDll = Join-Path $wv2Dir "lib\net462\Microsoft.Web.WebView2.Core.dll"

if (Test-Path $coreDll) {
    Write-Host "WebView2 SDK already present at $wv2Dir"
    exit 0
}

$depsDir = Join-Path $root "deps"
if (-not (Test-Path $depsDir)) { New-Item -ItemType Directory -Path $depsDir -Force | Out-Null }
$nupkg = Join-Path $depsDir "webview2.zip"

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Write-Host "Downloading Microsoft.Web.WebView2 NuGet package..."
Invoke-WebRequest -Uri "https://www.nuget.org/api/v2/package/Microsoft.Web.WebView2/1.0.2903.40" -OutFile $nupkg

if (Test-Path $wv2Dir) { Remove-Item $wv2Dir -Recurse -Force }
[System.IO.Compression.ZipFile]::ExtractToDirectory($nupkg, $wv2Dir)
Write-Host "Restored WebView2 SDK into $wv2Dir"
