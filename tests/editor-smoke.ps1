# Reuse the built UI and compile an isolated host. Only this test host simulates
# absent LibreOffice and chooses paths in place of the Windows Save dialog.
[CmdletBinding()]
param([string]$WebView2Dir)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (!$WebView2Dir) {
    $WebView2Dir = @($env:NUGET_PACKAGES, "$env:USERPROFILE\.nuget\packages") |
        Where-Object { $_ } | ForEach-Object { Join-Path $_ 'microsoft.web.webview2\1.0.4022.49' } |
        Where-Object { Test-Path $_ } | Select-Object -First 1
}
if (!$WebView2Dir) { throw 'Specify -WebView2Dir as for build.ps1' }
$wv = Join-Path (Resolve-Path $WebView2Dir).ProviderPath 'lib\net462'
$run = Join-Path $root ('bin\smoke-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path "$run\saved" -Force | Out-Null
$exe = Join-Path $root 'bin\homeffice办公.exe'
$assembly = [System.Reflection.Assembly]::Load([IO.File]::ReadAllBytes($exe))
$zip = Join-Path $run 'bundle.zip'
$source = $assembly.GetManifestResourceStream("bundle.zip")
$file = [IO.File]::Create($zip)
try { $source.CopyTo($file) } finally { $file.Dispose(); $source.Dispose() }

function Copy-TestSource($name, $from, $to) {
    $original = Get-Content -LiteralPath (Join-Path $root $name) -Raw
    if (!$original.Contains($from)) { throw "Check the test stub for $name" }
    $original.Replace($from, $to) | Set-Content -LiteralPath (Join-Path $run $name) -Encoding utf8
}
Copy-TestSource 'Program.cs' 'Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SuyeOffice"' 'Environment.CurrentDirectory, "profile-root"'
Copy-TestSource 'Conversion.cs' 'public static string FindOffice()' 'public static string FindOffice() { return null; } static string UnusedLookup()'
Copy-TestSource 'EditorFiles.cs' 'return dialog.ShowDialog(this) == DialogResult.OK ? dialog.FileName : null;' 'if(File.Exists("cancel")) return null; return Path.GetFullPath(Path.Combine("saved",Path.GetFileName(suggested)));'
$files = (Get-ChildItem $root -File -Filter *.cs | Where-Object Name -notin @('Program.cs','Conversion.cs','EditorFiles.cs')).FullName
$files += (Get-ChildItem $run -Filter *.cs).FullName
$app = Join-Path $run 'Test.exe'
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:winexe /codepage:65001 /platform:x64 /langversion:5 "/win32manifest:$root\App.manifest" "/win32icon:$root\icon.ico" "/out:$app" "/resource:$zip,bundle.zip" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Web.Extensions.dll "/r:$wv\Microsoft.Web.WebView2.Core.dll" "/r:$wv\Microsoft.Web.WebView2.WinForms.dll" @files
if ($LASTEXITCODE) { throw 'Test host compile failed' }

$profile = $env:WEBVIEW2_USER_DATA_FOLDER
$argsBefore = $env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS
try {
    $env:WEBVIEW2_USER_DATA_FOLDER = Join-Path $run 'profile'
    $env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS = '--remote-debugging-port=0 --force-device-scale-factor=1 --disable-background-timer-throttling --disable-renderer-backgrounding --disable-backgrounding-occluded-windows'
    $p = Start-Process -FilePath $app -WorkingDirectory $run -WindowStyle Hidden -PassThru
    $portFile = Join-Path $run 'profile\EBWebView\DevToolsActivePort'
    for ($i=0; $i -lt 150 -and !(Test-Path $portFile) -and !$p.HasExited; $i++) { Start-Sleep -Milliseconds 100 }
    $port = Get-Content -LiteralPath $portFile -TotalCount 1
    node "$PSScriptRoot\editor-smoke.cjs" $port $run
    if ($LASTEXITCODE) { throw 'Desktop smoke tests failed' }
} finally {
    $env:WEBVIEW2_USER_DATA_FOLDER = $profile
    $env:WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS = $argsBefore
    if ($p -and !$p.WaitForExit(2500) -and $p.Path -eq $app) { $p.Kill() }
}
