[CmdletBinding()]
param(
    [switch]$ReinstallOffice
)

$ErrorActionPreference = 'Stop'

# Resolve module path for loading the scrub orchestrator
$root = (Resolve-Path ".\").Path
$artifactRoot = "$root\release\OfficeScrubC2R"
$modulePath = "$artifactRoot\OfficeScrubC2R.psd1"

if (-not (Test-Path $modulePath)) {
    Write-Warning "Release module not found at $modulePath. Ensure you run .\build.ps1 first."
    return
}

Write-Host "Importing module from release directory: $modulePath" -ForegroundColor Cyan
Import-Module -Name $modulePath -Force

# Locate winget since it might not be in the direct path for this PS session
$wingetPath = "$env:LOCALAPPDATA\Microsoft\WindowsApps\winget.exe"
if (-not (Test-Path $wingetPath)) {
    throw "Winget not found at $wingetPath. Cannot run End-to-End install tests."
}

$officePackageId = "Microsoft.Office"

function Test-IsOfficeInstalled {
    $installed = & $wingetPath list --id $officePackageId --accept-source-agreements
    
    # Winget outputs MSIX notification packages under the same ID search which are not the core Office suite.
    # We strictly want to know if the traditional 'Microsoft 365 Apps' (Microsoft.Office) is present.
    $matches = $installed | Select-String -Pattern "^.*?Microsoft\.Office\s"
    if ($matches) {
        return $true
    }
    return $false
}

function Install-Office {
    Write-Host "Installing Microsoft Office via winget..." -ForegroundColor Yellow
    & $wingetPath install --id $officePackageId --exact --accept-package-agreements --accept-source-agreements --silent
}

function Uninstall-OfficeWinget {
    Write-Host "Uninstalling Microsoft Office via winget..." -ForegroundColor Yellow
    & $wingetPath uninstall --id $officePackageId --exact --silent
}

if (-not (Test-IsOfficeInstalled)) {
    Write-Host "Office is not currently installed. Installing to setup test baseline..." -ForegroundColor Cyan
    Install-Office
    if (-not (Test-IsOfficeInstalled)) {
        throw "Failed to install Microsoft Office via winget. Aborting E2E test."
    }
} else {
    Write-Host "Office is already installed. Proceeding with scrub test." -ForegroundColor Green
}

# ----------------------------------------------------
# Core Module Execution
# ----------------------------------------------------
Uninstall-OfficeWinget

Write-Host "Initiating native Office Scrub through PowerShell module..." -ForegroundColor Cyan

try {
    # The module wraps the ExecuteWipe native call which handles registry, WIM, SPP, Shell, and file footprint deletion
    Invoke-OfficeScrub 
} catch {
    Write-Host "Exception details: $($_.Exception.ToString())" -ForegroundColor Red
    throw
}

Write-Host "Wait for operations to flush..."
Start-Sleep -Seconds 5

if (Test-IsOfficeInstalled) {
    Write-Error "Test Failed: Office still appears to be installed after scrub."
} else {
    Write-Host "Test Passed: Office was successfully scrubbed from the system." -ForegroundColor Green
}

if ($ReinstallOffice) {
    Install-Office
}

Write-Host "E2E Uninstallation test complete." -ForegroundColor Cyan
