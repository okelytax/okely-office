[CmdletBinding()]
param(
    [string]$InstallDir = '',
    [switch]$PurgeSettings,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$candidates = @()
if (-not [string]::IsNullOrWhiteSpace($InstallDir)) {
    $candidates += (Join-Path $InstallDir 'OKOSetup.exe')
}
$candidates += (Join-Path $RepoRoot 'dist\OKOSetup.exe')
$candidates += (Join-Path $env:LOCALAPPDATA 'OKO\bin\OKOSetup.exe')
$setupExe = $candidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $setupExe) {
    throw "Installer not found in $($candidates -join ', ')."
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
