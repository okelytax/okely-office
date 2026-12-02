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

Write-Host '=== Okely Office Validation & Deep Clean-Room Audit ==='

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
    @{ Name = 'FileUriAbsolutePath'; Regex = '(?i)file:/+[A-Z]:/' },
    @{ Name = 'TenantGuidHeader'; Regex = '(?i)(?:tenant[_-]?id|directory[_-]?id)\s*[:=]\s*[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}' },
    @{ Name = 'SensitivityLabel'; Regex = '(?i)(?:MSIP_Label_|<[^>]*SensitivityLabel|Confidential\s*-\s*Internal|Internal\s*Use\s*Only|Strictly\s*Confidential)' },
    @{ Name = 'HardcodedSecret'; Regex = '(?i)(?:ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|-----BEGIN (?:RSA |EC )?PRIVATE KEY-----)' },
    @{ Name = 'RealEmailAddress'; Regex = '(?i)[A-Z0-9._%+-]+@(?!example\.invalid\b|users\.noreply\.github\.com\b)[A-Z0-9.-]+\.[A-Z]{2,}' }
)
if ($currentUserName -and $currentUserName.Length -ge 3) {
    $escapedUser = [Regex]::Escape($currentUserName)
    $textPatterns += @{ Name = 'LocalMachineUsername'; Regex = "(?i)\b$escapedUser\b" }
}

# 2. Audit tracked/workspace text source files (exclude .git, bin, obj, dist)
$textExts = @('.cs', '.csproj', '.sln', '.props', '.xml', '.json', '.ps1', '.md', '.txt', '.config', '.yml', '.yaml', '.ini')
$sourceFiles = Get-ChildItem -Path $RepoRoot -Recurse -File | Where-Object {
    $rel = $_.FullName.Substring($RepoRoot.Length + 1)
    -not ($rel -match '^(?:\.git|dist|bin|obj)\\' -or $rel -match '\\(?:bin|obj)\\') -and
    ($textExts -contains $_.Extension.ToLowerInvariant())
}

foreach ($file in $sourceFiles) {
    $rel = $file.FullName.Substring($RepoRoot.Length + 1)
    if ($rel -eq 'scripts\validate.ps1') { continue }

    $content = [System.IO.File]::ReadAllText($file.FullName)
    foreach ($pat in $textPatterns) {
        $m = [Regex]::Match($content, $pat.Regex)
        if ($m.Success) {
            Add-Finding $rel $pat.Name "Matched '$($m.Value)'"
        }
    }
}

# 3. Deep multi-encoding binary & archive audit (Latin-1 + UTF-16LE offset 0 + UTF-16LE offset 1)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$latin1Enc = [System.Text.Encoding]::GetEncoding(28591)

function Compute-Sha256Hex([byte[]]$Bytes) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $hash = $sha.ComputeHash($Bytes)
        return ([BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant())
    } finally {
        $sha.Dispose()
    }
}

function Audit-BinaryBytes([string]$Label, [byte[]]$Bytes) {
    $latin1 = $latin1Enc.GetString($Bytes)
    $utf16Even = [System.Text.Encoding]::Unicode.GetString($Bytes)
    $utf16Odd = if ($Bytes.Length -gt 1) { [System.Text.Encoding]::Unicode.GetString($Bytes, 1, $Bytes.Length - 1) } else { '' }

    $checks = @(
        @{ Name = 'AbsoluteUserPath'; Regex = '(?i)[A-Z]:[\\/]{1,2}Users[\\/]' },
        @{ Name = 'FileUriAbsolutePath'; Regex = '(?i)file:/+[A-Z]:/' },
        @{ Name = 'SensitivityLabel'; Regex = '(?i)MSIP_Label_|<[^>]*SensitivityLabel' },
        @{ Name = 'HardcodedSecret'; Regex = '(?i)ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}' }
    )
    if ($currentUserName -and $currentUserName.Length -ge 3) {
        $escapedUser = [Regex]::Escape($currentUserName)
        $checks += @{ Name = 'LocalMachineUsername'; Regex = "(?i)[\\/]$escapedUser[\\/]" }
    }
    foreach ($chk in $checks) {
        if ([Regex]::IsMatch($latin1, $chk.Regex) -or
            [Regex]::IsMatch($utf16Even, $chk.Regex) -or
            [Regex]::IsMatch($utf16Odd, $chk.Regex)) {
            Add-Finding $Label $chk.Name "Binary matched forbidden pattern $($chk.Regex)"
        }
    }
}

function Audit-ZipEntries([string]$Label, [System.IO.Compression.ZipArchive]$Zip, [bool]$IsOfficePackage) {
    $seenNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $Zip.Entries) {
        $name = $entry.FullName
        if ($name.EndsWith('/')) { continue }

        # Structural ZIP safety checks (duplicate entries, path traversal, backslashes, drive letters)
        if (-not $seenNames.Add($name)) {
            Add-Finding "${Label}!$name" 'DuplicateZipEntry' 'Duplicate case-insensitive ZIP entry detected.'
        }
        if ($name -match '(?:^/|\\|:|(?:^|/)\.\.(?:/|$))') {
            Add-Finding "${Label}!$name" 'UnsafeZipPath' 'ZIP entry contains absolute path, traversal, backslash, or drive separator.'
        }
        if ($name -match '(?i)(?:^|/)(?:officeprofile\.ini|\.git(?:/|$))') {
            Add-Finding "${Label}!$name" 'PrivateOrVcsFile' 'Private profile or Git metadata found inside release archive.'
        }

        $ms = New-Object System.IO.MemoryStream
        $s = $entry.Open()
        $s.CopyTo($ms)
        $s.Dispose()
        $bytes = $ms.ToArray()
        $ms.Dispose()
        $entryLabel = "${Label}!$name"

        if ($IsOfficePackage) {
            if ($name -match '(?i)(?:^|/)labelinfo\.xml$') {
                Add-Finding $entryLabel 'SensitivityLabel' 'Office package contains labelinfo.xml.'
            }
            if ($name -match '(?i)(?:^|/)(?:customxml|embeddings|activex)/') {
                Add-Finding $entryLabel 'UnexpectedEmbeddedContent' 'Office package contains customXml, embeddings, or activeX.'
            }
            if ($name -match '(?i)^docProps/custom\.xml$' -and $bytes.Length -gt 0) {
                try {
                    [xml]$customXml = [System.Text.Encoding]::UTF8.GetString($bytes)
                    if ($customXml.DocumentElement.ChildNodes.Count -gt 0) {
                        Add-Finding $entryLabel 'NonEmptyCustomProperties' 'Office docProps/custom.xml is non-empty.'
                    }
                } catch {}
            }
            if ($name -match '(?i)^docProps/(core|app)\.xml$') {
                $xmlText = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($xmlText -match '(?i)<dc:creator>[^<]+</dc:creator>' -and $xmlText -notmatch '(?i)<dc:creator>\s*(?:Okely Office)?\s*</dc:creator>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral dc:creator metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)<cp:lastModifiedBy>[^<]+</cp:lastModifiedBy>' -and $xmlText -notmatch '(?i)<cp:lastModifiedBy>\s*(?:Okely Office)?\s*</cp:lastModifiedBy>') {
                    Add-Finding $entryLabel 'PersonalAuthorMetadata' 'Non-neutral cp:lastModifiedBy metadata detected in Office file.'
                }
                if ($xmlText -match '(?i)<(?:Company|Manager)>[^<\s][^<]*</(?:Company|Manager)>') {
                    Add-Finding $entryLabel 'CompanyMetadata' 'Non-empty Company or Manager metadata detected in Office app.xml.'
                }
                if ($xmlText -match '(?i)MSIP_Label|Sensitivity') {
                    Add-Finding $entryLabel 'SensitivityLabel' 'Sensitivity metadata detected in Office file.'
                }
            }
            if ($name -match '(?i)\.rels$') {
                $relText = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($relText -match '(?i)TargetMode\s*=\s*"External"') {
                    Add-Finding $entryLabel 'ExternalRelationship' 'Office package contains an External relationship.'
                }
            }
        }

        if ($name -match '(?i)\.(dll|exe)$') {
            Audit-BinaryBytes $entryLabel $bytes
        } elseif ($name -match '(?i)\.(xml|json|txt|rels)$') {
            $txt = [System.Text.Encoding]::UTF8.GetString($bytes)
            foreach ($pat in $textPatterns) {
                $m = [Regex]::Match($txt, $pat.Regex)
                if ($m.Success) { Add-Finding $entryLabel $pat.Name "Matched '$($m.Value)'" }
            }
        } else {
            Audit-BinaryBytes $entryLabel $bytes
        }
    }
}

function Audit-ZipOrOfficePackage([string]$ArchivePath) {
    $rel = $ArchivePath.Substring($RepoRoot.Length + 1)
    $ext = [IO.Path]::GetExtension($ArchivePath).ToLowerInvariant()
    $isOffice = $ext -in @('.xlsx', '.docx', '.pptx', '.xlam', '.dotm', '.ppam')
    $zip = [System.IO.Compression.ZipFile]::OpenRead($ArchivePath)
    try {
        Audit-ZipEntries $rel $zip $isOffice
    } finally {
        $zip.Dispose()
    }
}

# 4. Audit dist artifacts, embedded Payload.zip inside OkelyOfficeSetup.exe, manifest SHA-256 parity, and Prompt_*.txt parity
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

    # Verify manifest SHA-256 checksums, portable ZIP inventory, and Prompt_*.txt byte-for-byte source parity
    $manifestPath = Join-Path $distDir 'manifest.json'
    $portableZip = Get-ChildItem -Path $distDir -Filter 'OkelyOffice-*-portable.zip' -File | Select-Object -First 1
    if ((Test-Path $manifestPath) -and $portableZip) {
        $manifest = Get-Content -LiteralPath $manifestPath -Raw | ConvertFrom-Json
        $zip = [System.IO.Compression.ZipFile]::OpenRead($portableZip.FullName)
        try {
            $expectedFiles = @($manifest.Files | ForEach-Object { $_.FileName }) + @('manifest.json')
            $actualFiles = @($zip.Entries | Where-Object { -not $_.FullName.EndsWith('/') } | ForEach-Object { $_.FullName })
            $diff = Compare-Object ($expectedFiles | Sort-Object) ($actualFiles | Sort-Object)
            if ($diff) {
                Add-Finding $portableZip.Name 'ManifestInventoryMismatch' 'Portable ZIP file inventory differs from manifest.json.'
            }

            foreach ($rec in $manifest.Files) {
                $entry = $zip.GetEntry($rec.FileName)
                if ($null -eq $entry) {
                    Add-Finding $portableZip.Name 'MissingPayloadFile' "Missing manifest file $($rec.FileName)"
                    continue
                }
                $ms = New-Object System.IO.MemoryStream
                $s = $entry.Open(); $s.CopyTo($ms); $s.Dispose()
                $bytes = $ms.ToArray(); $ms.Dispose()
                $actualHash = Compute-Sha256Hex $bytes
                if ($actualHash -ne $rec.Sha256.ToLowerInvariant()) {
                    Add-Finding "$($portableZip.Name)!$($rec.FileName)" 'Sha256Mismatch' "Expected $($rec.Sha256), actual $actualHash"
                }
                if ($rec.FileName -like 'Prompt_*.txt') {
                    $srcPrompt = Join-Path $RepoRoot "src\OkelyOffice.Outlook\Prompts\$($rec.FileName)"
                    if (-not (Test-Path $srcPrompt)) {
                        Add-Finding $rec.FileName 'MissingPromptSource' "Prompt template source not found at $srcPrompt"
                    } else {
                        $srcHash = Compute-Sha256Hex ([System.IO.File]::ReadAllBytes($srcPrompt))
                        if ($srcHash -ne $actualHash) {
                            Add-Finding $rec.FileName 'PromptSourceMismatch' 'Packaged Prompt_*.txt differs from source template.'
                        }
                    }
                }
            }
            Write-Host "[OK] Manifest SHA-256, portable ZIP inventory ($($manifest.Files.Count) payloads), and Prompt_*.txt parity verified."
        } finally {
            $zip.Dispose()
        }
    }
}

# 5. Also audit any Office files anywhere in workspace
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

Write-Host "AUDIT PASSED: Scanned $($sourceFiles.Count) source files + dist binaries/archives (Latin-1 + UTF-16LE + manifest SHA-256) with 0 findings." -ForegroundColor Green
exit 0
