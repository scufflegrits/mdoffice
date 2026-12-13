#Requires -Version 7
<#
.SYNOPSIS
Puts the project's own Python in runtime/python, the version every tool here is tested with.

.DESCRIPTION
Reads python.json beside this script, downloads the build for this PC from Astral's
python-build-standalone release, refuses it unless its size and SHA-256 match, unpacks it, checks its version, and prints
the path of its python executable. If the right Python is already there, it only prints the path.
No installer runs and no administrator rights are needed. See ../python-runtime.md.

.EXAMPLE
pwsh runtime/Get-Python.ps1
#>
[CmdletBinding()]
param(
    # Downloads and unpacks again even if the right Python is already there.
    [switch] $Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$pin = Get-Content -Raw (Join-Path $PSScriptRoot 'python.json') | ConvertFrom-Json
$arch = [Runtime.InteropServices.RuntimeInformation]::OSArchitecture
$platform = if ($IsWindows -and $arch -eq 'X64') { 'windows-x64' } elseif ($IsMacOS -and $arch -eq 'Arm64') { 'macos-arm64' }
if (-not $platform) {
    $known = ($pin.platforms.PSObject.Properties.Name) -join ', '
    throw "No Python build is pinned for this PC ($([Runtime.InteropServices.RuntimeInformation]::OSDescription), $arch). Pinned: $known."
}
$build = $pin.platforms.$platform
$target = Join-Path $PSScriptRoot 'python'
$executable = Join-Path $target $build.executable
$marker = Join-Path $target 'mdoffice-pin.json'

if (-not $Force -and (Test-Path $marker)) {
    $installed = Get-Content -Raw $marker | ConvertFrom-Json
    if ($installed.sha256 -eq $build.sha256 -and (Test-Path $executable)) {
        Write-Information "Python $($pin.python) is already in place." -InformationAction Continue
        return $executable
    }
}

$work = Join-Path ([IO.Path]::GetTempPath()) ("mdoffice-python-" + [guid]::NewGuid())
$null = New-Item -ItemType Directory $work
try {
    $archive = Join-Path $work $build.file
    $url = $pin.source + [Uri]::EscapeDataString($build.file)
    try {
        Invoke-WebRequest -Uri $url -OutFile $archive -UseBasicParsing
    } catch {
        throw "Could not download Python from $url : $($_.Exception.Message)"
    }
    $bytes = (Get-Item $archive).Length
    $hash = (Get-FileHash -Algorithm SHA256 $archive).Hash.ToLowerInvariant()
    if ($bytes -ne $build.bytes -or $hash -ne $build.sha256) {
        throw "The file from $url does not match the pin, so it was not used. Expected $($build.bytes) bytes and SHA-256 $($build.sha256), got $bytes bytes and $hash."
    }
    Write-Information "Downloaded and checked $url" -InformationAction Continue

    # Windows 10 and later, and macOS, include tar.
    $unpacked = Join-Path $work 'unpacked'
    $null = New-Item -ItemType Directory $unpacked
    & tar -xzf $archive -C $unpacked
    if ($LASTEXITCODE -ne 0) { throw "tar could not unpack $($build.file) (exit code $LASTEXITCODE)." }
    $newPython = Join-Path $unpacked 'python'
    $newExecutable = Join-Path $newPython $build.executable
    if (-not (Test-Path $newExecutable)) { throw "The archive has no $($build.executable) under python/." }
    $version = (& $newExecutable -c 'import platform; print(platform.python_version())').Trim()
    if ($version -ne $pin.python) { throw "The unpacked Python reports version $version, not $($pin.python)." }

    if (Test-Path $target) { Remove-Item -Recurse -Force $target }
    Move-Item $newPython $target
    @{ python = $pin.python; build = $pin.build; platform = $platform; file = $build.file; sha256 = $build.sha256 } |
        ConvertTo-Json | Set-Content -Encoding utf8NoBOM $marker
    Write-Information "Python $version is ready." -InformationAction Continue
    return $executable
} finally {
    Remove-Item -Recurse -Force $work -ErrorAction SilentlyContinue
}
