$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$coreDll = Join-Path $root "deps\wv2\lib\net462\Microsoft.Web.WebView2.Core.dll"
$wfDll = Join-Path $root "deps\wv2\lib\net462\Microsoft.Web.WebView2.WinForms.dll"
$loaderDll = Join-Path $root "deps\wv2\runtimes\win-x64\native\WebView2Loader.dll"
$studioHtml = Join-Path $root "assets\studio.html"
$adaptersJson = Join-Path $root "assets\site-adapters.json"
$iconPath = Join-Path $root "assets\app.ico"
$appPngPath = Join-Path $root "assets\app.png"
$outExe = Join-Path $root "LeonardoEngineerStudio.exe"

$sources = @(
    (Join-Path $root "src\Models.cs"),
    (Join-Path $root "src\TextProtector.cs"),
    (Join-Path $root "src\CadConverter.cs"),
    (Join-Path $root "src\DxfEngine.cs"),
    (Join-Path $root "src\OfficeExcelEngine.cs"),
    (Join-Path $root "src\OfficeWordEngine.cs"),
    (Join-Path $root "src\OfficeComEngine.cs"),
    (Join-Path $root "src\ExcelPrintStudioEngine.cs"),
    (Join-Path $root "src\LayoutBeautifier.cs"),
    (Join-Path $root "src\CadPrinter.cs"),
    (Join-Path $root "src\AutoUpdater.cs"),
    (Join-Path $root "src\PromptComposer.cs"),
    (Join-Path $root "src\TitleBlockShield.cs"),
    (Join-Path $root "src\MainForm.cs"),
    (Join-Path $root "src\Program.cs")
)

$args = @(
    "/nologo",
    "/codepage:65001",
    "/target:winexe",
    "/platform:x64",
    "/optimize+",
    "/win32icon:$iconPath",
    "/out:$outExe",
    "/reference:System.dll",
    "/reference:System.Core.dll",
    "/reference:Microsoft.CSharp.dll",
    "/reference:System.Drawing.dll",
    "/reference:System.Windows.Forms.dll",
    "/reference:System.Web.Extensions.dll",
    "/reference:System.IO.Compression.dll",
    "/reference:System.IO.Compression.FileSystem.dll",
    "/reference:System.Xml.dll",
    "/reference:System.Xml.Linq.dll",
    "/reference:$coreDll",
    "/reference:$wfDll",
    "/resource:$coreDll,Microsoft.Web.WebView2.Core.dll",
    "/resource:$wfDll,Microsoft.Web.WebView2.WinForms.dll",
    "/resource:$loaderDll,WebView2Loader.dll",
    "/resource:$studioHtml,studio.html",
    "/resource:$adaptersJson,site-adapters.json",
    "/resource:$iconPath,app.ico",
    "/resource:$appPngPath,app.png"
) + $sources

Write-Host "Compiling single-file executable: $outExe"
& $csc @args
if ($LASTEXITCODE -ne 0) {
    throw "csc.exe failed with exit code $LASTEXITCODE"
}

$info = Get-Item $outExe
Write-Host ("Build succeeded: {0} ({1:N0} bytes)" -f $info.FullName, $info.Length)
