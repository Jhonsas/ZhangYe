param([switch]$Test)
$ErrorActionPreference = 'Stop'
$fx = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
if (-not (Test-Path (Join-Path $fx 'csc.exe'))) {
    $fx = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
}
$csc = Join-Path $fx 'csc.exe'
if (-not (Test-Path $csc)) { throw 'Please install .NET Framework 4.8.' }
$refs = @("/r:$fx\WPF\PresentationCore.dll", "/r:$fx\WPF\WindowsBase.dll",
          "/r:$fx\WPF\PresentationFramework.dll", '/r:System.Xaml.dll',
          '/r:System.IO.Compression.dll','/r:System.IO.Compression.FileSystem.dll','/r:System.Xml.Linq.dll')
$src = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'src') -Filter '*.cs' -File | Sort-Object Name | ForEach-Object FullName
$out = Join-Path $PSScriptRoot 'dist'
[void][System.IO.Directory]::CreateDirectory($out)
& $csc /nologo /codepage:65001 /optimize+ /debug- /target:winexe "/out:$out\ZhangYe.exe" $refs $src
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'Demo.cmd'),(Join-Path $PSScriptRoot '使用说明.txt') -Destination $out -Force
if ($Test) {
    $qa = Join-Path $PSScriptRoot 'tests\Smoke.cs'
    $runner = Join-Path $PSScriptRoot 'Smoke.exe'
    & $csc /nologo /codepage:65001 /define:TEST /target:exe "/out:$runner" $refs $src $qa
    if ($LASTEXITCODE -ne 0) { throw 'Test build failed.' }
    & $runner
    if ($LASTEXITCODE -ne 0) { throw 'Smoke tests failed.' }
}
Write-Output "Built $out\ZhangYe.exe"
