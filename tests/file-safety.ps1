param(
    [string]$WebView2Dir,
    [switch]$WithOffice
)

# Exercise the actual form and its production I/O code without showing a window.
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!$WebView2Dir) {
    foreach ($folder in @($env:NUGET_PACKAGES, (Join-Path $env:USERPROFILE '.nuget\packages'))) {
        if (!$folder) { continue }
        $candidate = Join-Path $folder 'microsoft.web.webview2\1.0.4022.49'
        if (Test-Path -LiteralPath $candidate) { $WebView2Dir = $candidate; break }
    }
}
if (!$WebView2Dir) { throw 'Specify -WebView2Dir as for build.ps1.' }
$bin = Join-Path $root 'bin\file-safety'
[void][IO.Directory]::CreateDirectory($bin)
$out = Join-Path $bin 'FileSafetyTest.exe'
$references = @('/r:System.IO.Compression.dll', '/r:System.IO.Compression.FileSystem.dll',
    '/r:System.Windows.Forms.dll', '/r:System.Drawing.dll', '/r:System.Web.Extensions.dll')
foreach ($name in 'Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll') {
    $dll = Join-Path $bin $name
    Copy-Item -LiteralPath (Join-Path $WebView2Dir "lib\net462\$name") -Destination $dll
    $references += "/r:$dll"
}
$sources = (Get-ChildItem -LiteralPath $root -File -Filter '*.cs').FullName
& $csc /nologo /platform:x64 /codepage:65001 /langversion:5 /main:Suye.MainForm "/out:$out" @references @sources (Join-Path $PSScriptRoot FileSafetyTest.cs)
if ($LASTEXITCODE) { throw 'Could not compile the storage tests.' }
Push-Location -LiteralPath $root
try {
    if ($WithOffice) { & $out '--office' } else { & $out }
    if ($LASTEXITCODE) { throw 'File safety regression failed.' }
} finally { Pop-Location }
