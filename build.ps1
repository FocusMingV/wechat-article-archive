[CmdletBinding()]
param([switch]$Test)
$ErrorActionPreference = 'Stop'
$fx = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
$csc = Join-Path $fx 'csc.exe'
if (!(Test-Path -LiteralPath $csc)) { throw 'Install .NET Framework 4.8 on Windows x64.' }
$common = @('/nologo','/utf8output','/codepage:65001','/platform:x64','/optimize+')
$ui = @("/r:$fx\WPF\UIAutomationClient.dll","/r:$fx\WPF\UIAutomationTypes.dll","/r:$fx\WPF\WindowsBase.dll")
$zip = @('/r:System.IO.Compression.dll','/r:System.IO.Compression.FileSystem.dll','/r:System.Xml.Linq.dll')
Push-Location -LiteralPath $PSScriptRoot
try {
    New-Item -ItemType Directory -Force -Path bin | Out-Null
    & $csc @common @ui /target:winexe /out:bin\Archive.exe Series.cs Archive.cs
    if ($LASTEXITCODE) { throw 'Archive build failed' }
    & $csc @common @zip /target:winexe /out:bin\Merge.exe Series.cs Merge.cs
    if ($LASTEXITCODE) { throw 'Merge build failed' }
    if ($Test) {
        & $csc @common @ui @zip /target:exe /main:SmokeTests /out:bin\SmokeTests.exe Series.cs Archive.cs Merge.cs SmokeTests.cs
        if ($LASTEXITCODE) { throw 'Test build failed' }
        & .\bin\SmokeTests.exe
        if ($LASTEXITCODE) { throw 'Test run failed' }
        & .\bin\SmokeTests.exe --strict
        if ($LASTEXITCODE) { throw 'Strict filter test failed' }
    }
} finally {
    Pop-Location
}
