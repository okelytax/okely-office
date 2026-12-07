[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\..'))
$work = Join-Path $env:TEMP ('OkelyOffice_AuditTest_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path (Join-Path $work 'scripts'), (Join-Path $work 'dist') -Force | Out-Null
$deny = Join-Path $env:TEMP ('OkelyOffice_DenyTest_' + [Guid]::NewGuid().ToString('N') + '.json')
$hostExe = (Get-Process -Id $PID).Path
try {
    Copy-Item -LiteralPath (Join-Path $repo 'scripts\validate.ps1') -Destination (Join-Path $work 'scripts\validate.ps1')
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $repo 'dist') -File) { Copy-Item -LiteralPath $file.FullName -Destination (Join-Path $work 'dist') }
    $prompts = Join-Path $work 'src\OkelyOffice.Outlook\Prompts'
    New-Item -ItemType Directory -Path $prompts -Force | Out-Null
    Get-ChildItem -LiteralPath (Join-Path $repo 'src\OkelyOffice.Outlook\Prompts') -Filter 'Prompt_*.txt' -File | ForEach-Object { Copy-Item -LiteralPath $_.FullName -Destination $prompts }
    [IO.File]::WriteAllText($deny, '{"terms":["AuditSentinelFixture"]}')
    [IO.File]::WriteAllText((Join-Path $work 'fixture.cs'), 'AuditSentinelFixture')
    $output = (& $hostExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $work 'scripts\validate.ps1') -SkipInstallerValidate -DenyListPath $deny -PrivateProfilePath '' 2>&1 | Out-String)
    if ($LASTEXITCODE -eq 0 -or $output -notmatch '\[PrivateIdentifier\] fixture.cs' -or $output -match "Matched 'AuditSentinelFixture'") {
        throw 'Source denylist detection or redaction regression failed.'
    }
    Remove-Item -LiteralPath (Join-Path $work 'fixture.cs')
    # A neutral production type name acts as a synthetic denylist entry, proving compiled and compressed payload inspection.
    [IO.File]::WriteAllText($deny, '{"terms":["CurrencyAmountConverter"]}')
    $output = (& $hostExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $work 'scripts\validate.ps1') -SkipInstallerValidate -DenyListPath $deny -PrivateProfilePath '' 2>&1 | Out-String)
    if ($LASTEXITCODE -eq 0 -or $output -notmatch 'portable.zip!OkelyOffice.Core.dll' -or $output -notmatch 'OkelyOfficeSetup.exe!Payload.zip!OkelyOffice.Core.dll') {
        throw ('Binary/archive/embedded-resource denylist regression failed: ' + $output)
    }
    [IO.File]::WriteAllText($deny, '{"terms":[]}')
    $output = (& $hostExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $work 'scripts\validate.ps1') -SkipInstallerValidate -DenyListPath $deny -PrivateProfilePath '' 2>&1 | Out-String)
    if ($LASTEXITCODE -ne 0) { throw ('Neutral package validation failed: ' + $output) }
    Remove-Item -LiteralPath (Join-Path $work 'dist\manifest.json')
    $output = (& $hostExe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $work 'scripts\validate.ps1') -SkipInstallerValidate -DenyListPath $deny -PrivateProfilePath '' 2>&1 | Out-String)
    if ($LASTEXITCODE -eq 0 -or $output -notmatch 'MissingArtifact') { throw 'Missing artefact must fail validation.' }
    Write-Host 'Validation integration regressions: 4 passed, 0 failed (source, packaged/embedded binaries, neutral package, missing artefact).'
} finally {
    $tempRoot = [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\') + '\'
    $resolved = [IO.Path]::GetFullPath($work)
    if (-not $resolved.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe test cleanup target.' }
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Recurse -Force }
    if (Test-Path -LiteralPath $deny) { Remove-Item -LiteralPath $deny }
}
# Expected failing validator child processes must not leak their exit status.
exit 0
