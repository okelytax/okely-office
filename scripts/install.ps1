[CmdletBinding()]
param(
    [string]$InstallDir = '',
    [string]$Hosts = 'excel,word,powerpoint,outlook',
    [switch]$ValidateOnly,
    [switch]$Quiet
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$setupExe = Join-Path $RepoRoot 'dist\OkelyOfficeSetup.exe'
if (-not (Test-Path $setupExe)) {
    throw "Installer not found at $setupExe. Run scripts\build.ps1 first."
}

$argsList = @()
if ($ValidateOnly) {
    $argsList += '--validate'
} else {
    $argsList += '--install'
    $argsList += @('--hosts', $Hosts)
}
if (-not [string]::IsNullOrWhiteSpace($InstallDir)) {
    $argsList += @('--install-dir', $InstallDir)
}
if ($Quiet) {
    $argsList += '--quiet'
}

& $setupExe @argsList
exit $LASTEXITCODE
