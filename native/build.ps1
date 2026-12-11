param(
    [Parameter(Mandatory = $true)][string]$OutputDirectory,
    [ValidatePattern('^\d+\.\d+\.\d+$')][string]$ReleaseVersion
)

$ErrorActionPreference = 'Stop'
$source = Join-Path $PSScriptRoot 'PresetUndoBridge.il'
$bridgeName = 'PresetUndoBridge'
if ($ReleaseVersion) { $bridgeName += '.' + $ReleaseVersion }
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$destination = (Resolve-Path -LiteralPath $OutputDirectory).Path
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\ilasm.exe'
$framework64 = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\ilasm.exe'
& $framework /nologo /quiet /dll /flags:2 /output:"$destination\$bridgeName.x86.xll" $source
if ($LASTEXITCODE -ne 0) { throw 'Could not build 32-bit WPS undo bridge.' }
& $framework64 /nologo /quiet /dll /flags:0 /x64 /pe64 /output:"$destination\$bridgeName.x64.xll" $source
if ($LASTEXITCODE -ne 0) { throw 'Could not build 64-bit WPS undo bridge.' }
