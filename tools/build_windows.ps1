param([string]$Python = '.\.venv\Scripts\python.exe')
$ErrorActionPreference = 'Stop'
$root = Resolve-Path (Join-Path $PSScriptRoot '..')
Set-Location $root
if (-not (Test-Path -LiteralPath $Python)) { throw "Python not found: $Python" }
& $Python -m PyInstaller --noconfirm --clean --onedir --windowed --name CATIE --paths src tools\gui_entry.py
if ($LASTEXITCODE -ne 0) { throw 'PyInstaller build failed.' }
$package = Join-Path $root 'dist\CATIE-Portable'
if (-not ([System.IO.Path]::GetFullPath($package)).StartsWith(([System.IO.Path]::GetFullPath((Join-Path $root 'dist')) + [System.IO.Path]::DirectorySeparatorChar), [StringComparison]::OrdinalIgnoreCase)) { throw 'Package path is outside dist.' }
if (Test-Path -LiteralPath $package) { Remove-Item -LiteralPath $package -Recurse -Force }
New-Item -ItemType Directory -Path $package | Out-Null
Copy-Item -LiteralPath (Join-Path $root 'dist\CATIE') -Destination $package -Recurse
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'install.ps1') -Destination $package
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'install.cmd') -Destination $package
Copy-Item -LiteralPath (Join-Path $root 'README.md') -Destination $package
$sample = Get-ChildItem -LiteralPath (Join-Path $root 'fixtures\light_sample') -File -Filter 'CATIE*.xlsx' | Select-Object -First 1
if (-not $sample) { throw 'Sample rule workbook is missing.' }
Copy-Item -LiteralPath $sample.FullName -Destination $package
$zip = Join-Path $root 'dist\CATIE-Portable.zip'
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
Compress-Archive -Path (Join-Path $package '*') -DestinationPath $zip
$intermediate = Join-Path $root 'build'
if (-not ([System.IO.Path]::GetFullPath($intermediate)).StartsWith(([System.IO.Path]::GetFullPath($root) + [System.IO.Path]::DirectorySeparatorChar), [StringComparison]::OrdinalIgnoreCase)) { throw 'Invalid intermediate path.' }
Remove-Item -LiteralPath $intermediate -Recurse -Force
Write-Host "Package: $zip"
