# Stages classic browser bundles for the editor's isolated window. PDF.js,
# its worker and fonts are already present at the web root for the reader.
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$Www)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$lib = Join-Path $Www 'editor/lib'
$licenses = Join-Path $Www 'licenses'
[void][IO.Directory]::CreateDirectory($lib)
[void][IO.Directory]::CreateDirectory($licenses)
$modules = Join-Path $PSScriptRoot 'node_modules'
$files = @{
    'chart.umd.min.js'    = 'chart.js/dist/chart.umd.min.js'
    'docx.iife.js'        = 'docx/dist/index.iife.js'
    'docx-preview.min.js' = 'docx-preview/dist/docx-preview.min.js'
    'jszip.min.js'        = 'jszip/dist/jszip.min.js'
    'marked.umd.js'       = 'marked/lib/marked.umd.js'
    'pdf-lib.min.js'      = 'pdf-lib/dist/pdf-lib.min.js'
    'purify.min.js'       = 'dompurify/dist/purify.min.js'
    'xlsx.full.min.js'    = '@e965/xlsx/dist/xlsx.full.min.js'
}
foreach ($item in $files.GetEnumerator()) {
    Copy-Item -LiteralPath (Join-Path $modules $item.Value) -Destination (Join-Path $lib $item.Key)
}
# build.ps1 already copies notices for shared packages including fflate.
foreach ($name in 'chart.js', '@kurkle/color', 'docx', 'nanoid') {
    $folder = Join-Path $modules $name
    $notices = @(Get-ChildItem -LiteralPath $folder -File | Where-Object { $_.Name -match '^(LICENSE|NOTICE)' })
    if (!$notices.Count) { throw "Missing license for $name" }
    foreach ($notice in $notices) {
        $target = $name.Replace('/','-').TrimStart('@') + '-' + $notice.Name
        Copy-Item -LiteralPath $notice.FullName -Destination (Join-Path $licenses $target)
    }
}
# These two npm packages also install server-side file and stream libraries
# that are not used by their standalone browser builds. See vendor/README.md.
$vendor = Join-Path $PSScriptRoot 'vendor'
$pinned = @{
    'exceljs/exceljs.min.js' = '7e49da68588e250dbb8bba190d2caa8ab3787cc0284bda1d8b2f805c4df742c9'
    'pptxgenjs/pptxgen.min.js' = '097f0b92e15035a72bba72b59ef1ece62ab45ec6075ac85fe0e2d80d3f59b8e3'
}
foreach ($item in $pinned.GetEnumerator()) {
    $file = Join-Path $vendor $item.Key
    $name = $item.Key.Split('/')[0]
    if ((Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash -ne $item.Value) {
        throw "Unexpected $name browser bundle. Check vendor/README.md."
    }
    Copy-Item -LiteralPath $file -Destination $lib
    Copy-Item -LiteralPath (Join-Path $vendor "$name/LICENSE") -Destination (Join-Path $licenses "$name-LICENSE")
}
Copy-Item -LiteralPath (Join-Path $vendor 'README.md') -Destination (Join-Path $licenses 'editor-sources.md')
