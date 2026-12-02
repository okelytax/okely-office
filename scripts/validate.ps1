[CmdletBinding()]
param(
    [switch]$SkipInstallerValidate
)

$ErrorActionPreference = 'Stop'
$RepoRoot = Split-Path -Parent $PSScriptRoot
$findings = New-Object System.Collections.Generic.List[string]

function Add-Finding([string]$File, [string]$Category, [string]$Detail) {
    $findings.Add("[$Category] $File : $Detail")
}

Write-Host '=== Okely Office Validation & Clean-Room Audit ==='

# 1. Run installer validation-only mode (read-only; zero registry/filesystem writes)
$setupExe = Join-Path $RepoRoot 'dist\OkelyOfficeSetup.exe'
if (-not $SkipInstallerValidate) {
    if (-not (Test-Path $setupExe)) {
        Add-Finding $setupExe 'MissingArtifact' 'dist\OkelyOfficeSetup.exe does not exist. Run scripts\build.ps1 first.'
    } else {
        Write-Host 'Running OkelyOfficeSetup.exe --validate...'
        & $setupExe --validate
        if ($LASTEXITCODE -ne 0) {
            Add-Finding $setupExe 'InstallerValidation' "OkelyOfficeSetup.exe --validate exited with code $LASTEXITCODE."
        }
    }
}

# Patterns forbidden in source, binaries, installers, archives, and Office metadata
$currentUserName = $env:USERNAME
$textPatterns = @(
    @{ Name = 'AbsoluteUserPath'; Regex = '(?i)[A-Z]:\\Users\\[^\\/:*?"<>|\r\n]+' },
    @{ Name = 'TenantGuidHeader'; Regex = '(?i)(?:tenant[_-]?id|directory[_-]?id)\s*[:=]\s*[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}' },
    @{ Name = 'SensitivityLabel'; Regex = '(?i)(?:MSIP_Label_|SensitivityLabel|Confidential\s*-\s*Internal|Internal\s*Use\s*Only|Strictly\s*Confidential)' },
    @{ Name = 'HardcodedSecret'; Regex = '(?i)(?:ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|-----BEGIN (?:RSA |EC )?PRIVATE KEY-----)' },
    @{ Name = 'RealEmailAddress'; Regex = '(?i)[A-Z0-9._%+-]+@(?!example\.invalid\b|users\.noreply\.github\.com\b)[A-Z0-9.-]+\.[A-Z]{2,}' }
)
if ($currentUserName -and $currentUserName.Length -ge 3) {
    $escapedUser = [Regex]::Escape($currentUserName)
    $textPatterns += @{ Name = 'LocalMachineUsername'; Regex = "(?i)\b$escapedUser\b" }
}

# 2. Audit tracked/workspace text source files (exclude .git, bin, obj, dist)
$textExts = @('.cs', '.csproj', '.sln', '.props', '.xml', '.json', '.ps1', '.md', '.txt', '.config', '.yml', '.yaml')
$sourceFiles = Get-ChildItem -Path $RepoRoot -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($RepoRoot.Length + 1)
    -not ($rel -match '^(?:\.git|dist|bin|obj)\\' -or $rel -match '\\(?:bin|obj)\\') -and
    ($textExts -contains $_.Extension.ToLowerInvariant())
}

foreach ($file in $sourceFiles) {
    $rel = $file.FullName.Substring($RepoRoot.Length + 1)
    # Skip auditing this validator script's own regex literal definitions
    if ($rel -eq 'scripts\validate.ps1') { continue }

    $content = [System.IO.File]::ReadAllText($file.FullName)
    foreach ($pat in $textPatterns) {
        $m = [Regex]::Match($content, $pat.Regex)
        if ($m.Success) {
            Add-Finding $rel $pat.Name "Matched '$($m.Value)'"
        }
    }
}

# 3. Audit generated binary artifacts & zip archives (including embedded Office OOXML parts if any)
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Audit-BinaryBytes([string]$Label, [byte[]]$Bytes) {
    $ascii = [System.Text.Encoding]::ASCII.GetString($Bytes)
    $utf16 = [System.Text.Encoding]::Unicode.GetString($Bytes)
    $checks = @(
        @{ Name = 'AbsoluteUserPath'; Regex = '(?i)[A-Z]:\\Users\\' },
        @{ Name = 'SensitivityLabel'; Regex = '(?i)MSIP_Label_' },
        @{ Name = 'HardcodedSecret'; Regex = '(?i)ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}' }
    )
    if ($currentUserName -and $currentUserName.Length -ge 3) {
        $escapedUser = [Regex]::Escape($currentUserName)
        $checks += @{ Name = 'LocalMachineUsername'; Regex = "(?i)\\$escapedUser\\" }
    }
    foreach ($chk in $checks) {
        if ([Regex]::IsMatch($ascii, $chk.Regex) -or [Regex]::IsMatch($utf16, $chk.Regex)) {
            Add-Finding $Label $chk.Name "Binary matched forbidden pattern $($chk.Regex)"
        }
    }
}

function Audit-ZipOrOfficePackage([string]$ArchivePath) {
    $rel = $ArchivePath.Substring($RepoRoot.Length + 1)
    $zip = [System.IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        foreach ($entry in $zip.Entries) {
            $ms = New-Object System.IO.MemoryStream
            $s = $entry.Open()
            $s.CopyTo($ms)
            $s.Dispose()
            $bytes = $ms.ToArray()
            $ms.Dispose()
            $entryLabel = "${rel}!$($entry.FullName)"

            if ($entry.FullName -match '(?i)docProps/(core|app|custom)\.xml$') {
                $xmlText = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($xmlText -match '(?i)<dc:creator>[^<]+</dc:creator>' -and $xmlText -notmatch '(?i)<dc:creator>\s*(?:Okely Office)?\s*</dc:creator>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral dc:creator metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>' -and $xmlText -notmatch '(?i)<cp:lastModifiedBy>\s*(?:Okely Office)?\s*</cp:lastModifiedBy>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral cp:lastModifiedBy metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)MSIP_Label|Sensitivity') {
                    Add-Finding $entryLabel 'SensitivityLabel' 'Sensitivity metadata detected in Office file.'
                }
            } elseif ($entry.FullName -match '(?i)\.(dll|exe)$') {
                Audit-BinaryBytes $entryLabel $bytes
            } elseif ($entry.FullName -match '(?i)\.(xml|json|txt)$') {
                $txt = [System.Text.Encoding]::UTF8.GetString($bytes)
                foreach ($pat in $textPatterns) {
                    $m = [Regex]::Match($txt, $pat.Regex)
                    if ($m.Success) { Add-Finding $entryLabel $pat.Name "Matched '$($m.Value)'" }
                }
            }
        }
    } finally {
        $zip.Dispose()
    }
}

$distDir = Join-Path $RepoRoot 'dist'
if (Test-Path $distDir) {
    Get-ChildItem -Path $distDir -Recurse -File | ForEach-Object {
        $rel = $_.FullName.Substring($RepoRoot.Length + 1)
        $ext = $_.Extension.ToLowerInvariant()
        if ($ext -in @('.exe', '.dll')) {
            Audit-BinaryBytes $rel ([System.IO.File]::ReadAllBytes($_.FullName))
        } elseif ($ext -in @('.zip', '.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')) {
            Audit-ZipOrOfficePackage $_.FullName
        } elseif ($ext -in @('.json', '.xml', '.txt')) {
            $txt = [System.IO.File]::ReadAllText($_.FullName)
            foreach ($pat in $textPatterns) {
                $m = [Regex]::Match($txt, $pat.Regex)
                if ($m.Success) { Add-Finding $rel $pat.Name "Matched '$($m.Value)'" }
            }
        }
    }
}

# Also audit any Office files anywhere in workspace (e.g. fixtures)
Get-ChildItem -Path $RepoRoot -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($RepoRoot.Length + 1)
    -not ($rel -match '^(?:\.git|dist)\\') -and ($_.Extension.ToLowerInvariant() -in @('.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam'))
} | ForEach-Object {
    Audit-ZipOrOfficePackage $_.FullName
}

Write-Host ''
if ($findings.Count -gt 0) {
    Write-Host "AUDIT BLOCKED: $($findings.Count) finding(s) detected:" -ForegroundColor Red
    foreach ($f in $findings) { Write-Host "  $f" -ForegroundColor Red }
    exit 1
}

Write-Host "AUDIT PASSED: Scanned $($sourceFiles.Count) source files + dist artifacts with 0 findings." -ForegroundColor Green
exit 0
