<#
.SYNOPSIS
    Build the portable Windows package for XML2Excel (dist\XML2Excel_Portable).

.DESCRIPTION
    Creates/reuses an isolated virtual environment (.venv-build), installs
    requirements-build.txt, runs PyInstaller with XML2Excel.spec, then copies
    template.xlsx + README.txt and creates dist\XML2Excel_Portable.zip.

.PARAMETER NoZip
    Do not create dist\XML2Excel_Portable.zip.

.PARAMETER SkipInstall
    Reuse the existing .venv-build environment without running pip install.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\build.ps1
#>
[CmdletBinding()]
param(
    [switch]$NoZip,
    [switch]$SkipInstall
)

$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot

function Invoke-External {
    param(
        [Parameter(Mandatory = $true)][string]$Command,
        [string[]]$Arguments = @(),
        [Parameter(Mandatory = $true)][string]$What
    )
    & $Command @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$What failed with exit code $LASTEXITCODE."
    }
}

function Find-Python {
    $candidates = @(
        @{ Command = "py";      Args = @("-3") },
        @{ Command = "python";  Args = @() },
        @{ Command = "python3"; Args = @() }
    )
    $previous = $ErrorActionPreference
    foreach ($candidate in $candidates) {
        if (-not (Get-Command $candidate.Command -ErrorAction SilentlyContinue)) {
            continue
        }
        $probeArgs = @($candidate.Args) + @("-c", "import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)")
        $ErrorActionPreference = "Continue"
        & $candidate.Command @probeArgs *> $null
        $code = $LASTEXITCODE
        $ErrorActionPreference = $previous
        if ($code -eq 0) {
            return $candidate
        }
    }
    throw "Python 3.10 or newer was not found in PATH. Install Python 3.12 x64 from https://www.python.org/downloads/windows/ and enable 'Add python.exe to PATH'."
}

Write-Host "======================================================================"
Write-Host "  XML2Excel - Build portable Windows package (onedir)"
Write-Host "======================================================================"

$python = Find-Python
$venvDir = Join-Path $PSScriptRoot ".venv-build"
$venvPython = Join-Path $venvDir "Scripts\python.exe"

if (-not (Test-Path -LiteralPath $venvPython)) {
    Write-Host "[1/5] Creating build virtual environment in .venv-build ..."
    Invoke-External -Command $python.Command -Arguments (@($python.Args) + @("-m", "venv", $venvDir)) -What "Creating virtual environment"
} else {
    Write-Host "[1/5] Reusing build virtual environment in .venv-build ..."
}

if ($SkipInstall) {
    Write-Host "[2/5] Skipping dependency installation (-SkipInstall)."
} else {
    Write-Host "[2/5] Installing build dependencies ..."
    Invoke-External -Command $venvPython -Arguments @("-m", "pip", "install", "--disable-pip-version-check", "--upgrade", "pip") -What "Upgrading pip"
    Invoke-External -Command $venvPython -Arguments @("-m", "pip", "install", "--disable-pip-version-check", "-r", "requirements-build.txt") -What "Installing build requirements"
}

Write-Host "[3/5] Running PyInstaller ..."
Invoke-External -Command $venvPython -Arguments @("-m", "PyInstaller", "--noconfirm", "--clean", "XML2Excel.spec") -What "PyInstaller build"

Write-Host "[4/5] Copying template.xlsx and README.txt, creating zip ..."
$assembleArgs = @("tools\assemble_portable.py")
if ($NoZip) { $assembleArgs += "--no-zip" }
Invoke-External -Command $venvPython -Arguments $assembleArgs -What "Assembling portable folder"

Write-Host "[5/5] Verifying build output ..."
$required = @(
    "dist\XML2Excel_Portable\XML2Excel.exe",
    "dist\XML2Excel_Portable\template.xlsx",
    "dist\XML2Excel_Portable\README.txt"
)
foreach ($relative in $required) {
    if (-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot $relative))) {
        throw "Missing build output: $relative"
    }
}

Write-Host ""
Write-Host "======================================================================"
Write-Host "  BUILD SUCCEEDED"
Write-Host "  Folder : $(Join-Path $PSScriptRoot 'dist\XML2Excel_Portable')"
Write-Host "  Run    : dist\XML2Excel_Portable\XML2Excel.exe"
if (-not $NoZip) {
    Write-Host "  Zip    : dist\XML2Excel_Portable.zip"
}
Write-Host "======================================================================"
