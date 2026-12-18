[CmdletBinding()]
param(
    [switch]$Clean,
    [ValidateSet('Debug', 'Release')]
    [string]$Configuration = 'Release',
    [switch]$Sign,
    [string]$CertThumbprint,
    [string]$TimestampServer = 'http://timestamp.digicert.com',
    [string]$SignDescription = 'OfficeScrubC2R',
    [string]$SignUrl = 'https://github.com/Calvindd2f/OfficeScrubC2R'
)

$ErrorActionPreference = 'Stop'
$repoRoot = $PSScriptRoot
$artifactRoot = Join-Path $repoRoot 'artifacts'
$moduleRoot = Join-Path $artifactRoot 'module'
$moduleLib = Join-Path $moduleRoot 'lib\netstandard2.0'
$galleryRoot = Join-Path $artifactRoot 'psgallery'
$galleryModuleRoot = Join-Path $galleryRoot 'OfficeScrubC2R'
$currentModulePathFile = Join-Path $artifactRoot 'current-module.txt'
$currentGalleryModulePathFile = Join-Path $artifactRoot 'current-psgallery-module.txt'
$projectPath = Join-Path $repoRoot 'src\OfficeScrubC2R.PowerShell\OfficeScrubC2R.PowerShell.csproj'
$buildOutput = Join-Path $repoRoot "src\OfficeScrubC2R.PowerShell\bin\$Configuration\netstandard2.0"

if ($Clean -and (Test-Path -LiteralPath $artifactRoot)) {
    try {
        Remove-Item -LiteralPath $artifactRoot -Recurse -Force
    }
    catch {
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $moduleRoot = Join-Path $artifactRoot "module-$stamp"
        $moduleLib = Join-Path $moduleRoot 'lib\netstandard2.0'
        $galleryRoot = Join-Path $artifactRoot "psgallery-$stamp"
        $galleryModuleRoot = Join-Path $galleryRoot 'OfficeScrubC2R'
        Write-Warning "Could not remove '$artifactRoot' because files may be loaded by PowerShell. Writing fresh artifact to '$moduleRoot'."
    }
}

if (Test-Path -LiteralPath $galleryRoot) {
    try {
        Remove-Item -LiteralPath $galleryRoot -Recurse -Force
    }
    catch {
        $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
        $galleryRoot = Join-Path $artifactRoot "psgallery-$stamp"
        $galleryModuleRoot = Join-Path $galleryRoot 'OfficeScrubC2R'
        Write-Warning "Could not remove '$galleryRoot'. Writing fresh PSGallery package to '$galleryModuleRoot'."
    }
}

if (-not (Test-Path -LiteralPath $projectPath -PathType Leaf)) {
    throw "Project file not found: $projectPath"
}

Write-Host "Building OfficeScrubC2R binary module ($Configuration)" -ForegroundColor Cyan
dotnet build $projectPath -c $Configuration -nologo
if ($LASTEXITCODE -ne 0) {
    throw "dotnet build failed with exit code $LASTEXITCODE."
}

if (-not (Test-Path -LiteralPath (Join-Path $buildOutput 'OfficeScrubC2R.dll') -PathType Leaf)) {
    throw "Expected binary module was not created: $(Join-Path $buildOutput 'OfficeScrubC2R.dll')"
}

New-Item -ItemType Directory -Force -Path $moduleLib | Out-Null

Get-ChildItem -LiteralPath $buildOutput -File |
    Where-Object { $_.Extension -in '.dll', '.pdb', '.deps.json' } |
    Copy-Item -Destination $moduleLib -Force

foreach ($file in @('OfficeScrubC2R.psd1', 'OfficeScrubC2R.psm1', 'LICENSE', 'README.md', 'CHANGELOG.md', 'SECURITY.md')) {
    $source = Join-Path $repoRoot $file
    if (Test-Path -LiteralPath $source -PathType Leaf) {
        Copy-Item -LiteralPath $source -Destination $moduleRoot -Force
    }
}

if ($Sign) {
    Write-Host 'Signing OfficeScrubC2R binaries and PowerShell scripts' -ForegroundColor Cyan

    $signToolCmd = Get-Command -Name 'signtool.exe' -ErrorAction SilentlyContinue
    $signToolPath = if ($signToolCmd) {
        $signToolCmd.Source
    }
    else {
        Get-ChildItem -Path 'C:\Program Files (x86)\Windows Kits\10\bin\*\x64\signtool.exe' -ErrorAction SilentlyContinue |
            Sort-Object FullName -Descending |
            Select-Object -First 1 -ExpandProperty FullName
    }

    if (-not $signToolPath) {
        throw 'signtool.exe was not found on PATH or in Windows Kits 10. Install the Windows SDK Signing Tools to use -Sign.'
    }

    $dllTargets = @(
        (Join-Path $moduleLib 'OfficeScrubC2R.Core.dll'),
        (Join-Path $moduleLib 'OfficeScrubC2R.dll')
    )

    $signArgs = @('sign', '/fd', 'SHA256', '/tr', $TimestampServer, '/td', 'SHA256', '/d', $SignDescription, '/du', $SignUrl)
    if (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) {
        $signArgs += @('/sha1', $CertThumbprint.Trim())
    }
    else {
        $signArgs += '/a'
    }
    $signArgs += $dllTargets

    & $signToolPath @signArgs
    if ($LASTEXITCODE -ne 0) {
        throw "signtool sign failed with exit code $LASTEXITCODE."
    }

    $cert = if (-not [string]::IsNullOrWhiteSpace($CertThumbprint)) {
        $normalizedThumbprint = $CertThumbprint.Trim()
        Get-ChildItem -Path 'Cert:\CurrentUser\My', 'Cert:\LocalMachine\My' -CodeSigningCert -ErrorAction SilentlyContinue |
            Where-Object { $_.Thumbprint -eq $normalizedThumbprint } |
            Select-Object -First 1
    }
    else {
        Get-ChildItem -Path 'Cert:\CurrentUser\My', 'Cert:\LocalMachine\My' -CodeSigningCert -ErrorAction SilentlyContinue |
            Where-Object { $_.NotAfter -gt (Get-Date) } |
            Sort-Object NotAfter -Descending |
            Select-Object -First 1
    }

    if (-not $cert) {
        throw 'No matching code-signing certificate was found in Cert:\CurrentUser\My or Cert:\LocalMachine\My.'
    }

    $scriptTargets = @(
        (Join-Path $moduleRoot 'OfficeScrubC2R.psd1'),
        (Join-Path $moduleRoot 'OfficeScrubC2R.psm1')
    )

    foreach ($scriptFile in $scriptTargets) {
        $signature = Set-AuthenticodeSignature -FilePath $scriptFile -Certificate $cert -HashAlgorithm SHA256 -TimestampServer $TimestampServer
        if ($signature.Status -ne 'Valid') {
            throw "Failed to sign '$scriptFile': $($signature.Status) ($($signature.StatusMessage))"
        }
    }

    Write-Host 'Signed binaries and PowerShell module scripts successfully.' -ForegroundColor Green
}

New-Item -ItemType Directory -Force -Path $galleryModuleRoot | Out-Null
Get-ChildItem -LiteralPath $moduleRoot -Force |
    Copy-Item -Destination $galleryModuleRoot -Recurse -Force

$checksumPath = Join-Path $artifactRoot 'checksums.sha256'
Get-ChildItem -LiteralPath $moduleRoot -Recurse -File |
    Where-Object { $_.Extension -in '.dll', '.psd1', '.psm1' } |
    Sort-Object FullName |
    ForEach-Object {
        $hash = Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256
        '{0}  {1}' -f $hash.Hash.ToLowerInvariant(), $_.FullName.Substring($moduleRoot.Length + 1).Replace('\', '/')
    } |
    Set-Content -LiteralPath $checksumPath -Encoding ASCII

$relativeModuleRoot = $moduleRoot.Substring($artifactRoot.Length + 1)
Set-Content -LiteralPath $currentModulePathFile -Value $relativeModuleRoot -Encoding ASCII
$relativeGalleryModuleRoot = $galleryModuleRoot.Substring($artifactRoot.Length + 1)
Set-Content -LiteralPath $currentGalleryModulePathFile -Value $relativeGalleryModuleRoot -Encoding ASCII

Write-Host "Module artifact: $moduleRoot" -ForegroundColor Green
Write-Host "PSGallery package: $galleryModuleRoot" -ForegroundColor Green
Write-Host "Checksums: $checksumPath" -ForegroundColor Green
