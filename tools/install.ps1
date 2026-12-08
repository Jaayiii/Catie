param([switch]$Uninstall)
$ErrorActionPreference = 'Stop'
$packageRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$target = Join-Path $env:LOCALAPPDATA 'Programs\CATIE'
$menu = Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\CATIE.lnk'
if ($Uninstall) {
    $expected = [System.IO.Path]::GetFullPath((Join-Path $env:LOCALAPPDATA 'Programs\CATIE'))
    if ([System.IO.Path]::GetFullPath($target) -ne $expected) { throw 'Invalid uninstall path.' }
    if (Test-Path -LiteralPath $menu) { Remove-Item -LiteralPath $menu -Force }
    if (Test-Path -LiteralPath $target) { Remove-Item -LiteralPath $target -Recurse -Force }
    Write-Host 'CATIE uninstalled.'
    exit 0
}
$source = Join-Path $packageRoot 'CATIE'
$exe = Join-Path $source 'CATIE.exe'
if (-not (Test-Path -LiteralPath $exe)) { throw 'Package is missing CATIE.exe.' }
New-Item -ItemType Directory -Path $target -Force | Out-Null
Copy-Item -Path (Join-Path $source '*') -Destination $target -Recurse -Force
$shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut($menu)
$shortcut.TargetPath = Join-Path $target 'CATIE.exe'
$shortcut.WorkingDirectory = $target
$shortcut.Save()
Write-Host "CATIE installed to $target"
