# Builds dist\Local-Office.exe: Local Docs, Local Sheets and Local Slides in one Windows program
# (the three pages and their icons are embedded inside it).
# Needs only Python and the C# compiler that ships with Windows (.NET Framework 4).
#   powershell -ExecutionPolicy Bypass -File windows\build-exe.ps1
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$csc  = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
python (Join-Path $repo 'build.py') | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Building the pages failed.' }
if (-not (Test-Path (Join-Path $PSScriptRoot 'office.ico'))) { python (Join-Path $PSScriptRoot 'make_icons.py') | Out-Null }
$dist = Join-Path $repo 'dist'
$out  = Join-Path $dist 'Local-Office.exe'
$res  = @()
foreach ($p in 'Local-Docs.html', 'Local-Sheets.html', 'Local-Slides.html') { $res += "/resource:$(Join-Path $dist $p),$p" }
foreach ($i in 'office.ico', 'docs.ico', 'sheets.ico', 'slides.ico') { $res += "/resource:$(Join-Path $PSScriptRoot $i),$i" }
foreach ($i in 'docs.png', 'sheets.png', 'slides.png') { $res += "/resource:$(Join-Path $repo "mac\$i"),$i" }
& $csc /nologo /target:winexe /optimize+ "/out:$out" "/win32icon:$(Join-Path $PSScriptRoot 'office.ico')" @res `
       /reference:System.Windows.Forms.dll /reference:System.Drawing.dll (Join-Path $PSScriptRoot 'Launcher.cs')
if ($LASTEXITCODE -ne 0) { throw 'Compiling Local-Office.exe failed.' }
Write-Output $out
