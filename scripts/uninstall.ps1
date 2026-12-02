[CmdletBinding()]
param(
    [string]$InstallDir = '',
    [switch]$PurgeSettings,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$setupExe = Join-Path $RepoRoot 'dist\OkelyOfficeSetup.exe'
if (-not (Test-Path $setupExe)) {
    $installedSetup = Join-Path $env:LOCALAPPDATA 'OkelyOffice\bin\OkelyOfficeSetup.exe'
    if (Test-Path $installedSetup) { $setupExe = $installedSetup }
    else { throw "Installer not found at $setupExe or $installedSetup." }
}

$argsList = @('--uninstall')
if (-not [string]::IsNullOrWhiteSpace($InstallDir)) {
    $argsList += @('--install-dir', $InstallDir)
}
if ($PurgeSettings) {
    $argsList += '--purge-settings'
}
if ($Quiet) {
    $argsList += '--quiet'
}

& $setupExe @argsList
exit $LASTEXITCODE
