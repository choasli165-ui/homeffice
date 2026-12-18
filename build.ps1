# Windows x64, PowerShell 5.1+, .NET Framework 4.8. Run npm ci before the first build.
[CmdletBinding()]
param(
    [string]$WebView2Dir
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$esbuild = Join-Path $root 'node_modules\.bin\esbuild.cmd'
if (-not (Test-Path -LiteralPath $esbuild -PathType Leaf)) { throw '请在源码目录运行 npm ci 后再生成应用。' }
if (-not (Test-Path -LiteralPath $csc -PathType Leaf)) { throw '找不到 .NET Framework 4.8 的 C# 编译器。' }
$version = '1.0.4022.49'
if (-not $WebView2Dir) {
    $packages = @($env:NUGET_PACKAGES, (Join-Path $env:USERPROFILE '.nuget\packages'))
    foreach ($folder in $packages) {
        if (!$folder) { continue }
        $candidate = Join-Path $folder "microsoft.web.webview2\$version"
        if (Test-Path -LiteralPath $candidate -PathType Container) {
            $WebView2Dir = $candidate
            break
        }
    }
}
if (-not $WebView2Dir) { throw "请在本地 NuGet 缓存准备 Microsoft.Web.WebView2 $version 或传入 -WebView2Dir 包目录。" }
$WebView2Dir = (Resolve-Path -LiteralPath $WebView2Dir).ProviderPath
$bin = Join-Path $root 'bin'
[void][IO.Directory]::CreateDirectory($bin)
$bin = (Resolve-Path -LiteralPath $bin).ProviderPath
$stageName = '.stage-' + [Guid]::NewGuid().ToString('N')
$stage = Join-Path $bin $stageName
$bundle = Join-Path $stage 'bundle'
$www = Join-Path $bundle 'www'
$licenses = Join-Path $www 'licenses'
$zip = Join-Path $stage 'bundle.zip'
$exe = Join-Path $bin 'homeffice办公.exe'
Push-Location -LiteralPath $root
try {
    [void][IO.Directory]::CreateDirectory($licenses)
    $dlls = @('Microsoft.Web.WebView2.Core.dll','Microsoft.Web.WebView2.WinForms.dll')
    foreach ($dll in $dlls) {
        Copy-Item -LiteralPath (Join-Path $WebView2Dir "lib\net462\$dll") -Destination $bundle
    }
    Copy-Item -LiteralPath (Join-Path $WebView2Dir 'runtimes\win-x64\native\WebView2Loader.dll') -Destination $bundle
    foreach ($notice in 'LICENSE.txt','NOTICE.txt') {
        Copy-Item -LiteralPath (Join-Path $WebView2Dir $notice) -Destination (Join-Path $licenses "WebView2-$notice")
    }

    & $esbuild 'app.js' '--bundle' '--format=esm' '--splitting' '--minify' '--target=chrome125' '--external:/pdf.js' '--external:/pdf_viewer.js' "--outdir=$www"
    if ($LASTEXITCODE -ne 0) { throw '前端构建失败。' }
    foreach ($item in 'index.html','logo.svg','hero.svg','workspace.css','rail.css','grid.css','word.css','slides.css','pdfTools.css','style.css') {
        Copy-Item -LiteralPath $item -Destination $www
    }
    Copy-Item -LiteralPath (Join-Path $root 'templates') -Destination $bundle -Recurse
    $pdf = Join-Path $root 'node_modules\pdfjs-dist'
    Copy-Item -LiteralPath (Join-Path $pdf 'build\pdf.min.mjs') -Destination (Join-Path $www 'pdf.js')
    Copy-Item -LiteralPath (Join-Path $pdf 'build\pdf.worker.min.mjs') -Destination (Join-Path $www 'pdf.worker.js')
    Copy-Item -LiteralPath (Join-Path $pdf 'web\pdf_viewer.mjs') -Destination (Join-Path $www 'pdf_viewer.js')
    Copy-Item -LiteralPath (Join-Path $pdf 'web\pdf_viewer.css') -Destination $www
    foreach ($dir in 'web\images','standard_fonts','wasm','cmaps','iccs') {
        Copy-Item -LiteralPath (Join-Path $pdf $dir) -Destination $www -Recurse
    }
    $editor = Join-Path $www 'editor'
    [void][IO.Directory]::CreateDirectory($editor)
    Get-ChildItem -LiteralPath (Join-Path $root 'editor') -File | Where-Object {
        $_.Extension -in '.html','.js','.css'
    } | Copy-Item -Destination $editor
    Copy-Item -LiteralPath 'editor/NOTICE.md' -Destination (Join-Path $licenses 'Qingye-Office-MIT.md')
    & $esbuild 'editor/archive.mjs' '--bundle' '--format=iife' '--minify' '--target=chrome125' "--outfile=$editor/check-archive.js"
    if ($LASTEXITCODE -ne 0) { throw '编辑器预检模块构建失败。' }
    & (Join-Path $root 'editor-libs.ps1') -Www $www
    $packages = @('pdfjs-dist','lucide','@e965/xlsx','marked','pdf-lib','papaparse','dompurify','@pdf-lib/standard-fonts','@pdf-lib/upng','tslib','pako')
    $packages += @('fflate','docx-preview','jszip','lie','setimmediate','readable-stream','immediate','string_decoder','safe-buffer','process-nextick-args','util-deprecate','core-util-is','inherits')
    Copy-Item -LiteralPath (Join-Path $root 'node_modules\isarray\README.md') -Destination (Join-Path $licenses 'isarray-README.md')
    foreach ($module in $packages) {
        $folder = Join-Path $root ('node_modules\' + $module)
        $notices = @(Get-ChildItem -LiteralPath $folder -File | Where-Object { $_.Name -match '^(LICENSE|NOTICE|CopyrightNotice)' })
        if (!$notices.Count) { throw "未找到第三方许可文件 $module" }
        foreach ($notice in $notices) {
            $name = $module.Replace('/','-').TrimStart('@') + '-' + $notice.Name
            Copy-Item -LiteralPath $notice.FullName -Destination (Join-Path $licenses $name)
        }
    }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::CreateFromDirectory($bundle, $zip, [IO.Compression.CompressionLevel]::Optimal, $false)

    $options = @(
        '/nologo','/target:winexe','/platform:x64','/codepage:65001','/langversion:5','/optimize+',
        '/win32manifest:App.manifest','/win32icon:icon.ico',"/out:$exe","/resource:$zip,bundle.zip",
        '/reference:System.dll','/reference:System.Core.dll','/reference:System.Windows.Forms.dll',
        '/reference:System.Drawing.dll','/reference:System.Web.Extensions.dll',
        '/reference:System.IO.Compression.dll','/reference:System.IO.Compression.FileSystem.dll'
    )
    foreach ($dll in $dlls) { $options += '/reference:' + (Join-Path $bundle $dll) }
    & $csc @options 'Program.cs' 'MainForm.cs' 'Templates.cs' 'EditorFiles.cs' 'Files.cs' 'Actions.cs' 'Conversion.cs' 'Detect.cs' 'Compatibility.cs'
    if ($LASTEXITCODE -ne 0) { throw 'C# 编译失败。' }
    Write-Output $exe
}
finally {
    Pop-Location
    if (Test-Path -LiteralPath $stage -PathType Container) {
        $actual = (Resolve-Path -LiteralPath $stage).ProviderPath
        if ([IO.Path]::GetDirectoryName($actual) -eq $bin -and [IO.Path]::GetFileName($actual) -eq $stageName) {
            Remove-Item -LiteralPath $actual -Recurse -Force
        }
    }
}
