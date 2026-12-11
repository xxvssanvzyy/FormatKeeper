$ErrorActionPreference = 'Stop'
$taskRoot = $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
& $compiler /nologo /target:exe /platform:anycpu /out:"$taskRoot\dist\Tests.exe" /reference:"$taskRoot\dist\FormatPresets.dll" /reference:System.Core.dll /reference:Microsoft.CSharp.dll /reference:System.Windows.Forms.dll /reference:System.Drawing.dll (Join-Path $taskRoot 'tests\Tests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Test build failed' }
& "$taskRoot\dist\Tests.exe" "$taskRoot\tests\output"
if ($LASTEXITCODE -ne 0) { throw 'Tests failed' }
