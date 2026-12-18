$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$csc = Join-Path $env:WINDIR "Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$bin = Join-Path $root 'bin'
[void][IO.Directory]::CreateDirectory($bin)
$out = Join-Path $bin 'DetectTest.exe'
& $csc /nologo /codepage:65001 /langversion:5 "/out:$out" /r:System.IO.Compression.dll (Join-Path $root Detect.cs) (Join-Path $PSScriptRoot DetectTest.cs)
if ($LASTEXITCODE) {throw 'Detection tests failed to compile'}
& $out @args
if ($LASTEXITCODE) {throw 'File detection failed'}
