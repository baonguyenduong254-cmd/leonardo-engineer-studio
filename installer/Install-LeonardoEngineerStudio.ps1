param(
    [switch]$NoLaunch
)
$ErrorActionPreference = "Stop"

$pkgDir = $PSScriptRoot
$parentDir = Split-Path -Parent $pkgDir

function Find-InstallerFile($relCandidates) {
    foreach ($rel in $relCandidates) {
        $p1 = Join-Path $pkgDir $rel
        if (Test-Path $p1) { return (Resolve-Path $p1).Path }
        $p2 = Join-Path $parentDir $rel
        if (Test-Path $p2) { return (Resolve-Path $p2).Path }
    }
    return $null
}

$exeSrc = Find-InstallerFile @("LeonardoEngineerStudio.exe")
if (-not $exeSrc) {
    throw "Khong tim thay LeonardoEngineerStudio.exe trong thu muc cai dat."
}
$icoSrc = Find-InstallerFile @("assets\app.ico", "app.ico")
$pngSrc = Find-InstallerFile @("assets\app.png", "app.png")

$installRoot = Join-Path $env:LOCALAPPDATA "LeonardoEngineerStudio\App"
if (-not (Test-Path $installRoot)) {
    New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
}

$exeDst = Join-Path $installRoot "LeonardoEngineerStudio.exe"
$icoDst = Join-Path $installRoot "app.ico"
$pngDst = Join-Path $installRoot "app.png"

Write-Host "======================================================" -ForegroundColor Yellow
Write-Host "  Leonardo Engineer Studio v2.0.0 - Desktop Installer  " -ForegroundColor Yellow
Write-Host "======================================================" -ForegroundColor Yellow
Write-Host "Cai dat vao: $installRoot"

Copy-Item $exeSrc $exeDst -Force
if ($icoSrc) { Copy-Item $icoSrc $icoDst -Force }
if ($pngSrc) { Copy-Item $pngSrc $pngDst -Force }

$shell = New-Object -ComObject WScript.Shell

function Create-AppShortcut($lnkPath, $targetExe, $iconFile) {
    $sc = $shell.CreateShortcut($lnkPath)
    $sc.TargetPath = $targetExe
    $sc.WorkingDirectory = Split-Path -Parent $targetExe
    $sc.Description = "Leonardo Engineer Studio - CAD, Excel & Word AI Workspace"
    if ($iconFile -and (Test-Path $iconFile)) {
        $sc.IconLocation = "$iconFile,0"
    } else {
        $sc.IconLocation = "$targetExe,0"
    }
    $sc.Save()
}

$desktopDir = [Environment]::GetFolderPath("Desktop")
$desktopLnk = Join-Path $desktopDir "Leonardo Engineer Studio.lnk"
Create-AppShortcut $desktopLnk $exeDst $icoDst

$startMenuDir = Join-Path ([Environment]::GetFolderPath("Programs")) "Leonardo Engineer Studio"
if (-not (Test-Path $startMenuDir)) {
    New-Item -ItemType Directory -Path $startMenuDir -Force | Out-Null
}
$startLnk = Join-Path $startMenuDir "Leonardo Engineer Studio.lnk"
Create-AppShortcut $startLnk $exeDst $icoDst

$uninstPath = Join-Path $installRoot "Uninstall.ps1"
$uninstScript = @'
$ErrorActionPreference = "SilentlyContinue"
Remove-Item "$env:USERPROFILE\Desktop\Leonardo Engineer Studio.lnk" -Force
Remove-Item (Join-Path ([Environment]::GetFolderPath("Programs")) "Leonardo Engineer Studio") -Recurse -Force
Remove-Item (Join-Path $env:LOCALAPPDATA "LeonardoEngineerStudio\App") -Recurse -Force
Write-Host "Leonardo Engineer Studio uninstalled (settings & TM preserved)."
'@
Set-Content -Path $uninstPath -Value $uninstScript -Encoding UTF8

Write-Host "Da tao Desktop shortcut:   $desktopLnk" -ForegroundColor Green
Write-Host "Da tao Start Menu entry:   $startLnk" -ForegroundColor Green
Write-Host "Hoan tat cai dat!" -ForegroundColor Cyan

if (-not $NoLaunch) {
    Start-Process $exeDst
}
