#Requires -Version 5.1
<#
.SYNOPSIS
    PentPdf build: Werfs framework + PentPdf app, all /MT, links static PDFium.
.DESCRIPTION
    Direct cl.exe/link.exe/rc.exe driver (no CMake pipe issues). Produces one exe
    with no third-party DLLs. Use -Run to execute --selftest after a build.
.EXAMPLE
    pwsh -File build.ps1 release -Run
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [ValidateSet('release', 'debug', 'clean')]
    [string]$Target = 'release',
    [switch]$Clean,
    [switch]$Run,
    [string]$OutDir = $env:PENT_OUT
)

$ErrorActionPreference = 'Stop'
$Script = $MyInvocation.MyCommand.Path
$ProjectDir = Split-Path -Parent $Script
$Werfs = if ($env:WERFS_DIR) { $env:WERFS_DIR } else { 'D:\Cplusplus\Werfs' }
$VcpkgStatic = if ($env:VCPKG_ROOT) { Join-Path $env:VCPKG_ROOT 'installed\x64-windows-static' } else { 'c:\vcpkg\installed\x64-windows-static' }
$Luna = Join-Path $Werfs 'third_party\lunasvg'
$Pdfium = Join-Path $ProjectDir 'third_party\pdfium'

if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $ProjectDir 'build' }
$OutDir = [System.IO.Path]::GetFullPath($OutDir)
if ($Clean -or $Target -eq 'clean') {
    if (Test-Path -LiteralPath $OutDir) { Remove-Item -LiteralPath $OutDir -Recurse -Force }
    if ($Target -eq 'clean') { return }
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$ObjDir = Join-Path $OutDir 'obj'
New-Item -ItemType Directory -Force -Path $ObjDir | Out-Null

# ---------------------------------------------------------------------------
# MSVC environment (vswhere, with conventional fallbacks)
# ---------------------------------------------------------------------------
function Find-VcVars {
    $candidates = @('C:\Program Files (x86)\Microsoft Visual Studio\Installer\vswhere.exe')
    foreach ($root in @(${env:ProgramFiles(x86)}, $env:ProgramW6432, 'C:\Program Files (x86)')) {
        if (-not [string]::IsNullOrWhiteSpace($root)) {
            $candidates += Join-Path $root 'Microsoft Visual Studio\Installer\vswhere.exe'
        }
    }
    $candidates = $candidates | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -Unique
    foreach ($vswhere in $candidates) {
        $install = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 `
            -property installationPath 2>$null | Where-Object { $_ -and $_.Trim() } | Select-Object -First 1
        if ($install) {
            $bat = Join-Path $install.Trim() 'VC\Auxiliary\Build\vcvars64.bat'
            if (Test-Path -LiteralPath $bat) { return $bat }
        }
    }
    foreach ($root in @('C:\Program Files', $env:ProgramFiles, $env:ProgramW6432)) {
        if ([string]::IsNullOrWhiteSpace($root) -or -not (Test-Path -LiteralPath $root)) { continue }
        foreach ($edition in @('Enterprise', 'Professional', 'Community', 'BuildTools')) {
            $bat = Join-Path $root "Microsoft Visual Studio\2022\$edition\VC\Auxiliary\Build\vcvars64.bat"
            if (Test-Path -LiteralPath $bat) { return $bat }
        }
    }
    throw 'Visual Studio 2022 with the C++ workload was not found.'
}

$vcvars = Find-VcVars
$env:VSLANG = '1033'
foreach ($line in (cmd /c "call `"$vcvars`" >nul 2>&1 && set")) {
    if ($line -match '^([^=]+)=(.*)$') { Set-Item -Path "env:$($matches[1])" -Value $matches[2] }
}

function Invoke-Tool {
    param([Parameter(Mandatory)][string]$Exe, [string[]]$Arguments = @())
    & $Exe @Arguments | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "$Exe failed with exit code $LASTEXITCODE" }
}

# ---------------------------------------------------------------------------
# Paths and flags
# ---------------------------------------------------------------------------
$Includes = @(
    (Join-Path $Werfs 'framework\src'),
    (Join-Path $Werfs 'framework\src\core'),
    (Join-Path $Werfs 'framework\src\mvvm'),
    (Join-Path $Werfs 'framework\src\waml'),
    (Join-Path $Werfs 'framework\src\render'),
    (Join-Path $Werfs 'framework\src\platform'),
    (Join-Path $Werfs 'samples\shared'),
    (Join-Path $Luna 'include'),
    (Join-Path $Luna 'source'),
    (Join-Path $Luna 'plutovg\include'),
    (Join-Path $Luna 'plutovg\source'),
    (Join-Path $Pdfium 'include'),
    (Join-Path $VcpkgStatic 'include'),
    (Join-Path $ProjectDir 'app'),
    (Join-Path $ProjectDir 'app\resources'),
    (Join-Path $ProjectDir 'core'),
    (Join-Path $ProjectDir 'widgets'),
    (Join-Path $ProjectDir 'backends\pdf')
) | ForEach-Object { "/I$_" }

$Defs = @(
    '/DNOMINMAX', '/DWIN32_LEAN_AND_MEAN', '/DUNICODE', '/D_UNICODE',
    '/DLUNASVG_BUILD', '/DLUNASVG_BUILD_STATIC', '/DLUNASVG_DISABLE_LOAD_SYSTEM_FONTS',
    '/DPLUTOVG_BUILD', '/DPLUTOVG_BUILD_STATIC', '/DPLUTOVG_DISABLE_FONT_FACE_CACHE_LOAD',
    '/DWUI_VERSION_MAJOR=0', '/DWUI_VERSION_MINOR=1',
    '/DWUI_VERSION_PATCH=0', '/DWUI_VERSION_BUILD=0', '/DFPDF_STATIC'
)

if ($Target -eq 'debug') {
    $Cfg = @('/MTd', '/Od', '/Zi', '/D_DEBUG', '/DWUI_WAML_LOOSE_FILES=1')
} else {
    $Cfg = @('/MT', '/O2', '/Zi', '/DNDEBUG')
}
$Common = @('/nologo', '/c', '/std:c++20', '/EHsc', '/utf-8', '/W3',
            '/permissive-', '/MP', '/FS', '/Zc:__cplusplus', '/Zc:preprocessor') + $Defs + $Includes

# ---------------------------------------------------------------------------
# Source list
# ---------------------------------------------------------------------------
$FrameworkSources = @(
    'framework\src\core\Core.cpp', 'framework\src\core\Widget.cpp',
    'framework\src\core\Types.cpp', 'framework\src\core\Controls.cpp',
    'framework\src\core\Chart.cpp', 'framework\src\core\ChartData.cpp',
    'framework\src\core\Overlay.cpp', 'framework\src\core\Animation.cpp',
    'framework\src\core\VisualStates.cpp', 'framework\src\core\TextInput.cpp',
    'framework\src\mvvm\Binding.cpp', 'framework\src\mvvm\Converters.cpp',
    'framework\src\waml\Diagnostics.cpp', 'framework\src\waml\Parser.cpp',
    'framework\src\waml\StyleTriggers.cpp', 'framework\src\render\SoftwareRender.cpp',
    'framework\src\render\D2DRender.cpp',
    'framework\src\platform\Resources.cpp', 'framework\src\platform\FileDialogWin32.cpp',
    'framework\src\platform\Image.cpp', 'framework\src\platform\ImageWin32.cpp',
    'framework\src\platform\TextInputWin32.cpp',
    'samples\shared\SampleHost.cpp'
) | ForEach-Object { Join-Path $Werfs $_ }

$SvgCpp = Get-ChildItem -LiteralPath (Join-Path $Luna 'source') -Filter '*.cpp' -File | ForEach-Object { $_.FullName }
$SvgC = Get-ChildItem -LiteralPath (Join-Path $Luna 'plutovg\source') -Filter '*.c' -File | ForEach-Object { $_.FullName }

$AppSources = @()
foreach ($dir in @('app', 'core', 'widgets', 'backends\pdf')) {
    $full = Join-Path $ProjectDir $dir
    if (Test-Path -LiteralPath $full) {
        $AppSources += Get-ChildItem -LiteralPath $full -Filter '*.cpp' -File | ForEach-Object { $_.FullName }
    }
}

function Get-ObjectPath {
    param([Parameter(Mandatory)][string]$Source)
    $rel = $Source.Substring($ProjectDir.Length + 1)
    if ($Source.StartsWith($Werfs, [StringComparison]::OrdinalIgnoreCase)) {
        $rel = 'werfs_' + $Source.Substring($Werfs.Length + 1)
    } elseif ($Source.StartsWith($Luna, [StringComparison]::OrdinalIgnoreCase)) {
        $rel = 'luna_' + $Source.Substring($Luna.Length + 1)
    }
    $name = ($rel -replace '[\\/]', '_') -replace '\.(cpp|c)$', ''
    return Join-Path $ObjDir "$name.obj"
}

Write-Host "PentPdf $Target | MSVC /MT | output $OutDir" -ForegroundColor Cyan
$Objects = @()
foreach ($src in @($FrameworkSources) + @($SvgCpp) + @($SvgC) + @($AppSources)) {
    $obj = Get-ObjectPath -Source $src
    $Objects += $obj
    Invoke-Tool 'cl' ($Common + $Cfg + @("/Fo$obj", $src))
}

# ---------------------------------------------------------------------------
# Resources
# ---------------------------------------------------------------------------
$ResDir = Join-Path $ProjectDir 'app\resources'
$ResObj = Join-Path $ObjDir 'pent.res'
$VersionArgs = @(
    '/dWUI_VERSION_MAJOR=0', '/dWUI_VERSION_MINOR=1',
    '/dWUI_VERSION_PATCH=0', '/dWUI_VERSION_BUILD=0'
)
Invoke-Tool 'rc' (@('/nologo', "/fo$ResObj") + $VersionArgs + @(Join-Path $ResDir 'app.rc'))

# ---------------------------------------------------------------------------
# Link
# ---------------------------------------------------------------------------
$Exe = Join-Path $OutDir 'PentPdf.exe'
$PdfLib = Join-Path $Pdfium 'lib\pdfium-windows-x64.lib'
$Manifest = Join-Path $ResDir 'app.manifest'
$Libs = @(
    $PdfLib, 'd2d1.lib', 'dwrite.lib', 'windowscodecs.lib', 'ole32.lib',
    'shell32.lib', 'comctl32.lib', 'user32.lib', 'gdi32.lib',
    'version.lib', 'advapi32.lib', 'uuid.lib'
)
Invoke-Tool 'link' (@('/nologo', '/SUBSYSTEM:WINDOWS', '/MACHINE:X64',
                      '/MANIFEST:EMBED', "/MANIFESTINPUT:$Manifest", "/OUT:$Exe") +
                    $Objects + @($ResObj) + $Libs)
Write-Host "Built $Exe" -ForegroundColor Green

if ($Run) {
    Push-Location $OutDir
    try { & $Exe '--selftest'; Write-Host "selftest exit=$LASTEXITCODE" }
    finally { Pop-Location }
}
