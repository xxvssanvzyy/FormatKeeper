param([string]$OutputDirectory = (Join-Path $PSScriptRoot 'dist'))

$ErrorActionPreference = 'Stop'
$taskRoot = $PSScriptRoot
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$dist = (Resolve-Path -LiteralPath $OutputDirectory).Path
$versionSource = Join-Path $taskRoot 'src\ProductVersion.cs'
$sources = @('Core.cs', 'Undo.cs', 'Panel.cs', 'PresetIcon.cs', 'Floating.cs', 'Support.cs', 'Addin.cs') | ForEach-Object { Join-Path $taskRoot ('src\' + $_) }
$sources += $versionSource
$sources += Join-Path $taskRoot 'native\NativeUndo.cs'
$iconAsset = Join-Path $taskRoot 'assets\preset-icon.jpg'
$manifest = Join-Path $taskRoot 'app.manifest'
$installerManifest = Join-Path $taskRoot 'installer.manifest'
& $compiler /nologo /target:library /platform:anycpu /optimize+ /out:"$dist\FormatPresets.dll" /resource:"$iconAsset,FormatPresets.PresetIcon.jpg" /reference:System.Core.dll /reference:System.Runtime.Serialization.dll /reference:Microsoft.CSharp.dll /reference:System.Windows.Forms.dll /reference:System.Drawing.dll $sources
if ($LASTEXITCODE -ne 0) { throw 'DLL build failed' }
$releaseVersion = [Reflection.AssemblyName]::GetAssemblyName("$dist\FormatPresets.dll").Version.ToString(3)
& (Join-Path $taskRoot 'native\build.ps1') -OutputDirectory $dist -ReleaseVersion $releaseVersion
& $compiler /nologo /target:winexe /platform:anycpu /optimize+ /win32manifest:"$manifest" /out:"$dist\TableFormatPresets.exe" /reference:"$dist\FormatPresets.dll" /reference:System.Core.dll /reference:Microsoft.CSharp.dll /reference:System.Windows.Forms.dll /reference:System.Drawing.dll $versionSource (Join-Path $taskRoot 'src\Program.cs')
if ($LASTEXITCODE -ne 0) { throw 'EXE build failed' }
& $compiler /nologo /target:winexe /platform:anycpu /optimize+ /win32manifest:"$installerManifest" /out:"$dist\Setup.exe" /resource:"$dist\FormatPresets.dll,Setup.FormatPresets.dll" /resource:"$dist\PresetUndoBridge.$releaseVersion.x86.xll,Setup.PresetUndoBridge.x86.xll" /resource:"$dist\PresetUndoBridge.$releaseVersion.x64.xll,Setup.PresetUndoBridge.x64.xll" /reference:System.Windows.Forms.dll /reference:System.Drawing.dll $versionSource (Join-Path $taskRoot 'src\Installer.cs')
if ($LASTEXITCODE -ne 0) { throw 'Setup build failed' }
Copy-Item -LiteralPath (Join-Path $taskRoot 'TableFormatPresets.exe.config') -Destination (Join-Path $dist 'TableFormatPresets.exe.config') -Force
Write-Output 'Build succeeded.'
