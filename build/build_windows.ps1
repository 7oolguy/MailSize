# Builds dist\MailSize\ (a folder: MailSize.exe + _internal\) for the bitness of the Python used.
#   64-bit Python -> x64 build (for 64-bit Office); 32-bit Python -> x86 build (for 32-bit Office).
# MailSize loads Outlook's MAPI DLLs into its own process, so its bitness must match Office's.
#
# Run from any folder:  powershell -ExecutionPolicy Bypass -File build\build_windows.ps1
# Optional: $env:PYTHON = path to python.exe (default: py launcher, Python 3.12 64-bit).
# GitHub Actions runs this same script (see .github/workflows/release.yml).
#
# Why a folder and not --onefile: a onefile exe unpacks Python into %TEMP% and runs it from there,
# which antivirus ML models read as a malware loader (Defender flagged it as Trojan:Win32/Bearfoos.A!ml).
# For the same reason the PyInstaller bootloader is compiled here with MSVC (when Build Tools exist),
# so the exe doesn't share bytes with the stock bootloader that real malware also ships, and the exe
# carries a version resource (build\version_info.txt).
#
# "Continue", not "Stop": PowerShell 5.1 turns any native stderr line into a fatal error.
$ErrorActionPreference = "Continue"
Set-Location (Join-Path $PSScriptRoot "..")
$here = (Get-Location).Path

if (-not (Test-Path .venv)) {
  if ($env:PYTHON) { & $env:PYTHON -m venv .venv } else { py -3.12 -m venv .venv }
  if ($LASTEXITCODE) { throw "venv creation failed" }
}
$py = ".venv\Scripts\python.exe"
$bits = (& $py -c "import struct; print(struct.calcsize('P') * 8)").Trim()
$arch = if ($bits -eq "64") { "x64" } else { "x86" }
$version = (& $py -c "import re; print(re.search(r'__version__ = \x22(.+?)\x22', open('mailsize/__init__.py', encoding='utf-8').read())[1])").Trim()
Write-Host "MailSize $version, $arch ($bits-bit Python)"

# Pinned versions (requirements-build.txt). PyInstaller is installed separately below.
$pins = Get-Content requirements-build.txt | Where-Object { $_ -match "^\s*[A-Za-z]" }
$pywin32 = $pins | Where-Object { $_ -match "^pywin32==" }
$pyinstaller = ($pins | Where-Object { $_ -match "^pyinstaller==" }) -replace "^pyinstaller==", ""
& $py -m pip install -q --upgrade pip
& $py -m pip install -q $pywin32
if ($LASTEXITCODE) { throw "pip install pywin32 failed" }

# PyInstaller with a locally compiled bootloader, once per venv and version (marker file).
$marker = ".venv\bootloader-$pyinstaller-$arch.txt"
if (-not (Test-Path $marker)) {
  $vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
  $vs = if (Test-Path $vswhere) { & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath | Select-Object -First 1 }
  if ($vs) {
    Write-Host "Compiling the PyInstaller $pyinstaller bootloader ($arch) with MSVC: $vs"
    $vcvars = Join-Path $vs "VC\Auxiliary\Build\vcvarsall.bat"
    $target = if ($arch -eq "x64") { "x64" } else { "x86" }
    cmd /c "call `"$vcvars`" $target >nul && set PYINSTALLER_COMPILE_BOOTLOADER=1&& `"$py`" -m pip install -q --force-reinstall --no-cache-dir --no-binary pyinstaller pyinstaller==$pyinstaller"
    if ($LASTEXITCODE) { throw "bootloader compile failed" }
    "compiled $(Get-Date -Format s)" | Set-Content $marker
  } else {
    Write-Warning "MSVC Build Tools not found: using PyInstaller's prebuilt bootloader (more antivirus false positives)."
    & $py -m pip install -q pyinstaller==$pyinstaller
    if ($LASTEXITCODE) { throw "pip install pyinstaller failed" }
  }
}

# Version resource from the template, filled with this version.
New-Item -ItemType Directory -Force build\pyi | Out-Null
$v4 = (($version -split "\." | ForEach-Object { [int]$_ }) + @(0, 0, 0, 0))[0..3] -join ", "
(Get-Content build\version_info.txt -Raw).Replace("{V4}", $v4).Replace("{V}", $version) |
  Set-Content build\pyi\version_info.txt -Encoding UTF8

# Absolute paths: PyInstaller resolves relative ones against --specpath.
if (Test-Path dist\MailSize) { Remove-Item dist\MailSize -Recurse -Force }
& .venv\Scripts\pyinstaller.exe --noconfirm --clean --onedir --windowed --noupx --name MailSize `
  --version-file "$here\build\pyi\version_info.txt" `
  --paths "$here" --hidden-import win32timezone `
  --distpath dist --workpath build\pyi --specpath build\pyi "$here\build\launcher.py"
if ($LASTEXITCODE) { throw "pyinstaller failed" }
"$version" | Set-Content dist\VERSION
"$arch" | Set-Content dist\ARCH
Write-Host "Built: dist\MailSize\MailSize.exe ($version, $arch)"
