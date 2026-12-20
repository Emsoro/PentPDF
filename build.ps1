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
    [switch]$NoCcache,
    [string]$CcacheDir = "",
    [string]$OutDir = $env:PENT_OUT
)

$ErrorActionPreference = 'Stop'
$Script = $MyInvocation.MyCommand.Path
$ProjectDir = Split-Path -Parent $Script
function Find-Werfs {
    $candidates = @()
    if (-not [string]::IsNullOrWhiteSpace($env:WERFS_DIR)) { $candidates += $env:WERFS_DIR }
    $candidates += @(
        'D:\Work\CPlusPlus\Werfs',
        'D:\Cplusplus\Werfs',
        (Join-Path $ProjectDir '..\Werfs')
    )
    foreach ($candidate in $candidates) {
        if ([string]::IsNullOrWhiteSpace($candidate)) { continue }
        try { $full = [System.IO.Path]::GetFullPath($candidate) } catch { continue }
        if ((Test-Path -LiteralPath (Join-Path $full 'framework\src')) -and
            (Test-Path -LiteralPath (Join-Path $full 'third_party\lunasvg\source'))) { return $full }
    }
    throw 'Werfs source tree not found. Set WERFS_DIR to a Werfs checkout (with framework\src and third_party\lunasvg\source).'
}

$Werfs = Find-Werfs
$VcpkgStatic = if ($env:VCPKG_ROOT) { Join-Path $env:VCPKG_ROOT 'installed\x64-windows-static' } else { 'c:\vcpkg\installed\x64-windows-static' }
$Luna = Join-Path $Werfs 'third_party\lunasvg'
$Pdfium = Join-Path $ProjectDir 'third_party\pdfium'
$DepsDir = Join-Path $ProjectDir 'third_party\cache'

if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $ProjectDir 'build' }
$OutDir = [System.IO.Path]::GetFullPath($OutDir)

# Link cannot overwrite the exe while it is running. Close this output's
# process up front so a rebuild always produces the current code.
$TargetExe = Join-Path $OutDir 'PentPDF.exe'
$running = @(Get-CimInstance Win32_Process -Filter "Name='PentPDF.exe'" |
    Where-Object { $_.ExecutablePath -and
        [string]::Equals($_.ExecutablePath, $TargetExe, [StringComparison]::OrdinalIgnoreCase) })
if ($running.Count -gt 0) {
    Write-Host "Closing running PentPDF.exe before build..." -ForegroundColor DarkGray
    foreach ($proc in $running) {
        Stop-Process -Id $proc.ProcessId -Force -ErrorAction SilentlyContinue
        Wait-Process -Id $proc.ProcessId -Timeout 5 -ErrorAction SilentlyContinue
    }
}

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

# ---------------------------------------------------------------------------
# ccache (optional): caches MSVC objects outside build\ so -Clean keeps them.
# Install with: winget install Ccache.Ccache. Pass -NoCcache to bypass it.
# ---------------------------------------------------------------------------
$Ccache = $null
if (-not $NoCcache) {
    $cc = Get-Command ccache -ErrorAction SilentlyContinue
    if ($cc) {
        $Ccache = $cc.Source
    } else {
        $candidates = @(
            (Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Links\ccache.exe'),
            (Join-Path $env:ProgramFiles 'ccache\ccache.exe'),
            (Join-Path $env:USERPROFILE 'scoop\shims\ccache.exe')
        )
        foreach ($candidate in $candidates) {
            if (Test-Path -LiteralPath $candidate) { $Ccache = $candidate; break }
        }
    }
    if ($Ccache) {
        if (-not $CcacheDir) {
            $CcacheDir = if ($env:CCACHE_DIR) { $env:CCACHE_DIR } else { Join-Path $ProjectDir '.ccache' }
        }
        New-Item -ItemType Directory -Force -Path $CcacheDir | Out-Null
        $env:CCACHE_DIR = $CcacheDir
        if (-not $env:CCACHE_MAXSIZE) { $env:CCACHE_MAXSIZE = '5G' }
        Write-Host "ccache: $Ccache (cache: $CcacheDir)" -ForegroundColor DarkGray
    } else {
        Write-Warning 'ccache not found (install: winget install Ccache.Ccache); building without compiler cache.'
    }
}

function Invoke-Tool {
    param([Parameter(Mandatory)][string]$Exe, [string[]]$Arguments = @())
    & $Exe @Arguments | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "$Exe failed with exit code $LASTEXITCODE" }
}

# ---------------------------------------------------------------------------
# Third-party dependencies: fetch once into ignored paths when missing.
# ---------------------------------------------------------------------------
function Save-Download {
    param(
        [Parameter(Mandatory)][string[]]$Urls,
        [Parameter(Mandatory)][string]$Path,
        [string]$Sha256
    )
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Path) | Out-Null
    $tmp = "$Path.part"
    Write-Host "Downloading $([System.IO.Path]::GetFileName($Path)) ..." -ForegroundColor Yellow
    $downloaded = $false
    $lastError = ''
    foreach ($url in $Urls) {
        try {
            # curl handles GitHub redirects and large release assets more reliably
            # than Invoke-WebRequest on Windows PowerShell.
            $curlArgs = @('-sSL', '--fail', '--retry', '5', '--retry-all-errors',
                          '--connect-timeout', '30', '-H', 'User-Agent: pwsh')
            if ($url -like 'https://api.github.com/*') { $curlArgs += @('-H', 'Accept: application/octet-stream') }
            & curl.exe @curlArgs -o $tmp $url | Out-Null
            if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $tmp)) { $downloaded = $true; break }
        } catch { $lastError = $_.Exception.Message }
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
    }
    if (-not $downloaded) {
        try {
            $iwrArgs = @{ Uri = $Urls[0]; OutFile = $tmp; UseBasicParsing = $true; TimeoutSec = 900 }
            if ($Urls[0] -like 'https://api.github.com/*') {
                $iwrArgs['Headers'] = @{ Accept = 'application/octet-stream'; 'User-Agent' = 'pwsh' }
            }
            Invoke-WebRequest @iwrArgs
            $downloaded = $true
        } catch { $lastError = $_.Exception.Message }
    }
    if (-not $downloaded) { throw "Failed to download $($Urls[0]) : $lastError" }
    if ($Sha256 -and ((Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash.ToLowerInvariant() -ne $Sha256)) {
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        throw "SHA-256 mismatch for $($Urls[0])"
    }
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

# PDFium static lib built with /MT (CODE_PLAN.md section 1.2). The GitHub API
# asset URL is a fallback because github.com/.../download can be intermittent.
$PdfLib = Join-Path $Pdfium 'lib\pdfium-windows-x64.lib'
if (-not (Test-Path -LiteralPath $PdfLib)) {
    Save-Download -Urls @(
        'https://api.github.com/repos/kernoeb/pdfium-static/releases/assets/751304080',
        'https://github.com/kernoeb/pdfium-static/releases/download/chromium%2F8136/pdfium-windows-x64.lib'
    ) -Path $PdfLib -Sha256 '4645107b7368422853f78995e43d2f49e639d9df0369ea12a9e4ebe439c54dec'
}

# nlohmann/json is header-only: prefer vcpkg, otherwise use a cached copy.
$VcpkgInclude = Join-Path $VcpkgStatic 'include'
$JsonInclude = Join-Path $DepsDir 'include'
if (Test-Path -LiteralPath (Join-Path $VcpkgInclude 'nlohmann\json.hpp')) {
    $JsonInclude = $VcpkgInclude
} elseif (-not (Test-Path -LiteralPath (Join-Path $JsonInclude 'nlohmann\json.hpp'))) {
    Save-Download -Urls @(
        'https://github.com/nlohmann/json/releases/download/v3.11.3/json.hpp',
        'https://cdn.jsdelivr.net/gh/nlohmann/json@v3.11.3/single_include/nlohmann/json.hpp'
    ) -Path (Join-Path $JsonInclude 'nlohmann\json.hpp') `
      -Sha256 '9bea4c8066ef4a1c206b2be5a36302f8926f7fdc6087af5d20b417d0cf103ea6'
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
    $JsonInclude,
    (Join-Path $ProjectDir 'app'),
    (Join-Path $ProjectDir 'app\resources'),
    (Join-Path $ProjectDir 'core'),
    (Join-Path $ProjectDir 'widgets'),
    (Join-Path $ProjectDir 'backends\pdf'),
    (Join-Path $ProjectDir 'backends\epub'),
    (Join-Path $ProjectDir 'backends\docx'),
    (Join-Path $ProjectDir 'backends\xlsx'),
    (Join-Path $ProjectDir 'third_party\pugixml'),
    $VcpkgInclude
) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) -and (Test-Path -LiteralPath $_) } |
   ForEach-Object { "/I$_" }

$Defs = @(
    '/DNOMINMAX', '/DWIN32_LEAN_AND_MEAN', '/DUNICODE', '/D_UNICODE',
    '/DLUNASVG_BUILD', '/DLUNASVG_BUILD_STATIC', '/DLUNASVG_DISABLE_LOAD_SYSTEM_FONTS',
    '/DPLUTOVG_BUILD', '/DPLUTOVG_BUILD_STATIC', '/DPLUTOVG_DISABLE_FONT_FACE_CACHE_LOAD',
    '/DWUI_VERSION_MAJOR=1', '/DWUI_VERSION_MINOR=5',
    '/DWUI_VERSION_PATCH=0', '/DWUI_VERSION_BUILD=0', '/DFPDF_STATIC'
)

# ccache cannot cache MSVC compiles that write PDB debug info per object (/Zi);
# /Z7 embeds the debug info in the .obj and is cacheable.
$DebugInfo = if ($Ccache) { '/Z7' } else { '/Zi' }
if ($Target -eq 'debug') {
    $Cfg = @('/MTd', '/Od', $DebugInfo, '/D_DEBUG', '/DWUI_WAML_LOOSE_FILES=1')
} else {
    $Cfg = @('/MT', '/O2', $DebugInfo, '/DNDEBUG')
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
    'framework\src\core\TextBuffer.cpp', 'framework\src\core\Theme.cpp',
    'framework\src\core\Highlight.cpp', 'framework\src\core\Navigation.cpp',
    'framework\src\mvvm\Binding.cpp', 'framework\src\mvvm\Converters.cpp',
    'framework\src\waml\Diagnostics.cpp', 'framework\src\waml\Parser.cpp',
    'framework\src\waml\StyleTriggers.cpp',     'framework\src\render\SoftwareRender.cpp',
    'framework\src\render\D2DRender.cpp', 'framework\src\platform\AppWindowWin32.cpp',
    'framework\src\platform\Resources.cpp', 'framework\src\platform\FileDialogWin32.cpp',
    'framework\src\platform\Image.cpp', 'framework\src\platform\ImageWin32.cpp',
    'framework\src\platform\TextInputWin32.cpp',
    'samples\shared\SampleHost.cpp'
) | ForEach-Object { Join-Path $Werfs $_ }

$SvgCpp = Get-ChildItem -LiteralPath (Join-Path $Luna 'source') -Filter '*.cpp' -File | ForEach-Object { $_.FullName }
$SvgC = Get-ChildItem -LiteralPath (Join-Path $Luna 'plutovg\source') -Filter '*.c' -File | ForEach-Object { $_.FullName }

$AppSources = @()
foreach ($dir in @('app', 'core', 'widgets', 'backends\pdf', 'backends\epub', 'backends\docx', 'backends\xlsx')) {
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

# pugixml is compiled into the exe (MIT, no DLL). It is a single source file and
# is not picked up by the directory scan above because third_party is not an app
# source directory.
$PugixmlSource = Join-Path $ProjectDir 'third_party\pugixml\pugixml.cpp'

Write-Host "PentPdf $Target | MSVC /MT | output $OutDir" -ForegroundColor Cyan
$Objects = @()
foreach ($src in @($FrameworkSources) + @($SvgCpp) + @($SvgC) + @($AppSources) + @($PugixmlSource)) {
    $obj = Get-ObjectPath -Source $src
    $Objects += $obj
    if ($Ccache) {
        Invoke-Tool $Ccache (@('cl') + $Common + $Cfg + @("/Fo$obj", $src))
    } else {
        Invoke-Tool 'cl' ($Common + $Cfg + @("/Fo$obj", $src))
    }
}

# ---------------------------------------------------------------------------
# Resources
# ---------------------------------------------------------------------------
$ResDir = Join-Path $ProjectDir 'app\resources'
$ResObj = Join-Path $ObjDir 'pent.res'
$VersionArgs = @(
    '/dWUI_VERSION_MAJOR=1', '/dWUI_VERSION_MINOR=5',
    '/dWUI_VERSION_PATCH=0', '/dWUI_VERSION_BUILD=0'
)
Invoke-Tool 'rc' (@('/nologo', "/fo$ResObj") + $VersionArgs + @(Join-Path $ResDir 'app.rc'))

# ---------------------------------------------------------------------------
# Link
# ---------------------------------------------------------------------------
$Exe = Join-Path $OutDir 'PentPDF.exe'
$Manifest = Join-Path $ResDir 'app.manifest'
$ZLib = Join-Path $VcpkgStatic 'lib\zlib.lib'
if (-not (Test-Path -LiteralPath $ZLib)) { $ZLib = 'zlib.lib' }
$Libs = @(
    $PdfLib, $ZLib, 'd2d1.lib', 'dwrite.lib', 'windowscodecs.lib', 'ole32.lib',
    'shell32.lib', 'comctl32.lib', 'user32.lib', 'gdi32.lib',
    'version.lib', 'advapi32.lib', 'uuid.lib', 'winhttp.lib', 'winspool.lib'
)
Invoke-Tool 'link' (@('/nologo', '/SUBSYSTEM:WINDOWS', '/MACHINE:X64',
                      '/MANIFEST:EMBED', "/MANIFESTINPUT:$Manifest", "/OUT:$Exe") +
                    $Objects + @($ResObj) + $Libs)
Write-Host "Built $Exe" -ForegroundColor Green

if ($Ccache) {
    Write-Host 'ccache stats:'
    & $Ccache --show-stats
}

if ($Run) {
    Push-Location $OutDir
    try { & $Exe '--selftest'; Write-Host "selftest exit=$LASTEXITCODE" }
    finally { Pop-Location }
}
