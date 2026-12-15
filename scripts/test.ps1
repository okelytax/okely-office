[CmdletBinding()]
param(
    [ValidateSet('Release', 'Debug')]
    [string]$Configuration = 'Release',
    [switch]$Integration,
    [switch]$LiveOffice,
    [switch]$DirectOffice,
    [string]$Hosts = 'all',
    [string]$OutlookProfile = ''
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot

Write-Host '=== 1. Unit Tests ==='
$unitExe = Join-Path $RepoRoot "tests\OKO.Tests\bin\$Configuration\OKO.Tests.exe"
if (-not (Test-Path $unitExe)) {
    throw "Unit test binary not found at $unitExe. Run scripts\build.ps1 first."
}
& $unitExe
$unitExit = $LASTEXITCODE
if ($unitExit -ne 0) {
    exit $unitExit
}

if ($Integration) {
    Write-Host ''
    Write-Host '=== 2. Integration Tests (safe adapters by default) ==='
    $intExe = Join-Path $RepoRoot "tests\OKO.IntegrationTests\bin\$Configuration\OKO.IntegrationTests.exe"
    $setupExe = Join-Path $RepoRoot 'dist\OKOSetup.exe'
    if (-not (Test-Path $intExe) -or -not (Test-Path $setupExe)) {
        throw 'Integration test runner or dist\OKOSetup.exe not found. Run scripts\build.ps1 first.'
    }
    $intArgs = @('--setup-exe', $setupExe, '--hosts', $Hosts)
    if ($LiveOffice) { $intArgs += '--live-office' }
    if ($DirectOffice) { $intArgs += '--direct-office' }
    if (-not [string]::IsNullOrWhiteSpace($OutlookProfile)) {
        $intArgs += @('--outlook-profile', $OutlookProfile)
    }
    & $intExe @intArgs
    $integrationExit = $LASTEXITCODE
    if ($integrationExit -ne 0) { exit $integrationExit }
    & (Join-Path $RepoRoot 'tests\OKO.IntegrationTests\ValidateRegression.ps1')
}
