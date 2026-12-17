# Windows cutover and rollback

This is a manual runbook. Building and validation do not install the suite. Complete pre-flight before disabling any existing installation. Never upload local backups, custom brand profiles, customised prompts, mailbox exports, logs, or test documents to GitHub.

## Accepted Outlook limitation in 09f0ef2

The cutover to `09f0ef2dedc4844ae1c68a3bc357a9e3cc92c8c0` was accepted on 3 December 2026 (Australia/Perth) with a save-first limitation. On the tested Classic Outlook installation, a brand-new unsaved item reports its parent as Outbox, despite having no EntryID, no recipients, and `Submitted=False`. The existing Outbox guard therefore blocks formatting until the draft is saved to Drafts. Formatting and table styling then passed on the same test item.

Save a new draft with **Ctrl+S** and confirm it is in Drafts before using formatting, Approval, or export commands while running the accepted `09f0ef2` installation. Keep the submitted-message and Outbox guards enabled.

### Status of the save-first correction: verified formatting on 4 December 2026

- **Implemented and installed:** A narrowly scoped, fail-closed `MailOutboxGuard` correction in `OKO.Core` and `OKO.Outlook` permits positively verified transient unsaved compose items without auto-saving formatting targets. Submitted and persisted Outbox messages remain blocked, with Explorer folder checks before item retrieval and guard rechecks before mutations/exports. The approved build from `f101492a65599141d57a0b348dfd3697479243f9` replaced the earlier `09f0ef2` installation on 4 December 2026 (Australia/Perth).
- **Verification completed:** Windows build, automated regressions, installer validation, and clean-room auditing passed. All four installed add-ins then loaded on startup, displayed one Ribbon with external profile controls, and passed basic disposable-content smoke checks. In native Classic Outlook, a new recipient-free draft still had an empty `EntryID` after its first successful formatting command; repeated formatting, table styling, and list/text preservation passed. The draft remained unsubmitted and was discarded unsaved. See [the verification record](TESTING.md#verified-fresh-install-4-december-2026).
- **Remaining live checks:** Approval, exports, inline responses, shared stores, and actual queued/submitted-message transport cases are not claimed as live-verified. The save-first workaround above remains historical guidance for `09f0ef2`, rather than a requirement for the tested formatting flow in the new build. No mail was sent or queued by the tests, and no Office process was force-closed.

Use a normal, 64-bit PowerShell session as the Office user. Do not elevate. The suite remains .NET Framework 4.8, AnyCPU, per-user HKCU COM add-ins for Excel, Word, PowerPoint, and Classic Outlook. New Outlook is unsupported. No XLAM, DOTM, PPAM, PIA, VSTO, macro-policy change, or VBProject trust setting is required for the new suite.

## Installed Excel UI update: 4 December 2026

The approved build `3d3090cfba6cabddfa431ba2dab19bf75ecf4551` was installed after all four Office hosts were closed. The previous build and scoped registrations were backed up, all 11 installed files matched the candidate, and all four `LoadBehavior=3` entries and both COM CodeBase registry views were verified. The external profile, four customised prompts, and existing Excel ribbon customisation file retained their hashes.

Installed Excel startup, the full-width and 1280-pixel compact Home controls, and native gallery ordering passed disposable-workbook checks. The 26 `__` financial styles appeared before the 25 `_` model styles. In this setup, OKO still preceded Power Pivot and Custom; saved ribbon order was preserved. No Office process was force-closed and no email was sent or queued. Word, PowerPoint, and Classic Outlook were not retested in this update. See the [detailed installed Excel results](TESTING.md#installed-excel-home-and-style-update-4-december-2026) for scope and limitations. Backups and rollback material remain local and private; recording these results does not reinstall the suite.

## External profiles and clean reinstalls

Removing and reinstalling suite binaries and COM registrations preserves external user configuration. An existing valid profile can therefore populate organisation-specific colour labels and swatches immediately after a clean reinstall. The generic installer does not need to contain those values.

Normal profile discovery checks an explicit `OKO_PROFILE_PATH`, then `ProfilePath` in user settings, then local `profile.json` or `OfficeProfile.ini` in `%LOCALAPPDATA%\OKO` (and legacy local data directory fallback), and finally the roaming `%APPDATA%\Okely\OfficeFormaters\OfficeProfile.ini`. UNC/SMB paths (`\\` / `//`) are rejected, and legacy/roaming discovery is skipped for an isolated custom `OKO_DATA_DIR`. A valid roaming `Schema=1` profile can supply the palette without using the JSON importer. Custom `.txt`/`.md` prompts and saved `table-presets.json` remain in the external user data directory. Keep private profile values and prompts out of repository examples, binaries, test fixtures, and packaged prompt defaults.

In an imported JSON profile, `label` supplies the ribbon group title, `swatchLabels` supplies the colour-button names, and `palette` supplies the colours. Organisation-specific wording can therefore appear in the ribbon while the installed binaries and packaged defaults remain neutral. Confirm the active external profile before treating such wording as embedded branding; never copy private values into a repository example or verification record.

## 1. Pull, build, and validate first

Prerequisites: Git, .NET Framework 4.8+, and either Visual Studio Build Tools/MSBuild or a .NET SDK. If corporate policy blocks a script or unsigned executable, obtain an approved deployment route from IT; do not lower policy or add broad exclusions.

Keep all build, cache, temporary, test, and backup files in local storage:

```powershell
$ErrorActionPreference = 'Stop'
$repo = Join-Path $env:LOCALAPPDATA 'OKOBuild\src\oko'
$env:TEMP = Join-Path $env:USERPROFILE '.cache\OKO\Temp'
$env:TMP = $env:TEMP
$env:DOTNET_CLI_HOME = Join-Path $env:USERPROFILE '.cache\OKO\DotNetHome'
$env:NUGET_PACKAGES = Join-Path $env:USERPROFILE '.cache\OKO\NuGet'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_GENERATE_ASPNET_CERTIFICATE = 'false'
New-Item -ItemType Directory -Path (Split-Path $repo), $env:TEMP -Force | Out-Null
if (-not (Test-Path -LiteralPath (Join-Path $repo '.git'))) {
    git clone https://github.com/okelytax/oko.git $repo
    if ($LASTEXITCODE -ne 0) { throw 'Clone failed.' }
}
Set-Location -LiteralPath $repo
if (git status --porcelain) { throw 'The checkout has local changes. Preserve them before continuing.' }
git checkout main
if ($LASTEXITCODE -ne 0) { throw 'Checkout failed.' }
git pull --ff-only origin main
if ($LASTEXITCODE -ne 0) { throw 'Pull failed.' }
$approvedCommit = 'REPLACE_WITH_APPROVED_COMMIT_SHA'
if ((git rev-parse HEAD).Trim() -ne $approvedCommit) { throw 'HEAD is not the approved commit.' }

# If using the local SDK prepared for this review, expose it only to this session.
$localSdk = Join-Path $env:USERPROFILE '.cache\oko-dotnet'
if (Test-Path -LiteralPath (Join-Path $localSdk 'sdk')) { $env:PATH = "$localSdk;$env:PATH" }

.\scripts\build.ps1
if ($LASTEXITCODE -ne 0) { throw 'Build failed.' }
.\scripts\test.ps1 -Integration
if ($LASTEXITCODE -ne 0) { throw 'Tests failed.' }
.\scripts\validate.ps1
if ($LASTEXITCODE -ne 0) { throw 'Clean-room validation failed.' }
.\dist\OKOSetup.exe --validate
if ($LASTEXITCODE -ne 0) { throw 'Installer pre-flight failed.' }
$manifest = Get-Content -LiteralPath .\dist\manifest.json -Raw | ConvertFrom-Json
```

Replace the approved-commit placeholder with the SHA supplied with this runbook. The user-facing copy may already contain it. Do not substitute a later commit without reviewing it.

`test.ps1 -Integration` runs safe adapter/package regressions and does not register add-ins or start Office. `-Integration -DirectOffice` additionally tests disposable Excel, Word, PowerPoint, and Outlook WordEditor documents through unregistered add-in objects; close the selected host first. It does not establish native startup loading or Exchange behaviour. `-Integration -LiveOffice` installs/uninstalls and is restricted to a separate disposable Windows account/VM without an existing suite. A disposable Outlook profile alone does not isolate HKCU registrations.

The validator also reads the external profile, where present, to check for profile-colour and non-generic label leakage. For additional private names, domains, identifiers, or tenant values, keep an external JSON file such as `{"terms":["private value"]}` outside the checkout, then run:

```powershell
# Set this to your external file; never save its contents in the repository.
$privateAudit = Join-Path $env:LOCALAPPDATA 'OKOBuild\PrivateAudit\denylist.json'
if (Test-Path -LiteralPath $privateAudit) {
    .\scripts\validate.ps1 -DenyListPath $privateAudit
    if ($LASTEXITCODE -ne 0) { throw 'Private-content audit failed.' }
}
```

## 2. Back up the existing installation

Save your work and close Excel, Word, PowerPoint, and Classic Outlook manually. Do not terminate processes or send test mail. Keep these variables in the same PowerShell session until cutover finishes.

```powershell
function Assert-OfficeClosed {
    if (Get-Process EXCEL,WINWORD,POWERPNT,OUTLOOK -ErrorAction SilentlyContinue) {
        throw 'Close all four Office hosts before continuing.'
    }
}
Assert-OfficeClosed
$stamp = [DateTimeOffset]::Now.ToString('yyyy-MM-dd-HHmm')
$cutover = Join-Path $env:LOCALAPPDATA "OKOCutover\$stamp"
New-Item -ItemType Directory -Path $cutover, (Join-Path $cutover 'files'), (Join-Path $cutover 'registry'), (Join-Path $cutover 'quarantine'), (Join-Path $cutover 'new-package') -Force | Out-Null

$legacyOutlookKey = 'HKCU:\Software\Microsoft\Office\Outlook\Addins\Okely.OfficeFormaters.OutlookAddIn'
$legacyClass = 'HKCU:\Software\Classes\Okely.OfficeFormaters.OutlookAddIn\CLSID'
$legacyDll = $null
if (Test-Path -LiteralPath $legacyClass) {
    $clsid = (Get-Item -LiteralPath $legacyClass).GetValue('')
    $inproc = Get-Item -LiteralPath ('HKCU:\Software\Classes\CLSID\' + $clsid + '\InprocServer32')
    $legacyDll = ([Uri]$inproc.GetValue('CodeBase')).LocalPath
}
$templates = @(
    (Join-Path $env:APPDATA 'Microsoft\Excel\XLSTART\OKO_Office_Formater_Excel.xlam'),
    (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\OKO_Office_Formater_Word.dotm'),
    (Join-Path $env:APPDATA 'Microsoft\AddIns\OKO_Office_Formater_PowerPoint.ppam')
)
$profile = Join-Path $env:APPDATA 'Okely\OfficeFormaters\OfficeProfile.ini'
$userPrompts = Join-Path $env:LOCALAPPDATA 'OKO\Prompts'
$state = [ordered]@{ Commit=$approvedCommit; Files=@(); Registry=@(); ExcelOpen=@(); LegacyDll=$legacyDll; Templates=$templates }
$sources = @($templates | Where-Object { Test-Path -LiteralPath $_ })
if (Test-Path -LiteralPath $profile) { $sources += $profile }
if ($legacyDll) { $sources += @(Get-ChildItem -LiteralPath (Split-Path $legacyDll) -File | Select-Object -ExpandProperty FullName) }
if (Test-Path -LiteralPath $userPrompts) { $sources += @(Get-ChildItem -LiteralPath $userPrompts -Filter 'Prompt_*.*' -File | Where-Object { $_.Extension -in '.txt', '.md' } | Select-Object -ExpandProperty FullName) }
$index = 0
foreach ($source in ($sources | Select-Object -Unique)) {
    $index++
    $backup = Join-Path $cutover ('files\' + $index.ToString('000') + '-' + [IO.Path]::GetFileName($source))
    Copy-Item -LiteralPath $source -Destination $backup
    $hash = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash
    if ((Get-FileHash -LiteralPath $backup -Algorithm SHA256).Hash -ne $hash) { throw 'Backup hash mismatch.' }
    $state.Files += [ordered]@{ Source=$source; Backup=$backup; Hash=$hash; Template=($source -in $templates) }
}

# Back up only suite registrations. Leave unrelated Office add-ins, mail profiles, and security policy alone.
$registryKeys = @(
    $legacyOutlookKey,
    'HKCU:\Software\Microsoft\Office\8.0\PowerPoint\AddIns\OKO_Office_Formater_PowerPoint',
    'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\OKO_Office_Formater_PowerPoint'
)
foreach ($key in $registryKeys) {
    if (Test-Path -LiteralPath $key) {
        $backup = Join-Path $cutover ('registry\suite-' + $state.Registry.Count + '.reg')
        & reg.exe export ($key.Replace('HKCU:\','HKEY_CURRENT_USER\')) $backup /y
        if ($LASTEXITCODE -ne 0) { throw 'Registry backup failed.' }
        $state.Registry += [ordered]@{ Key=$key; Backup=$backup }
    }
}
$excelOptions = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (Test-Path -LiteralPath $excelOptions) {
    $key = Get-Item -LiteralPath $excelOptions
    foreach ($name in $key.GetValueNames()) {
        $value = [string]$key.GetValue($name)
        if ($name -match '^OPEN\d*$' -and $value -match 'OKO_Office_Formater_Excel\.xlam(?:"|\s|$)') {
            $state.ExcelOpen += [ordered]@{ Name=$name; Value=$value; Kind=[string]$key.GetValueKind($name) }
        }
    }
}
Copy-Item -LiteralPath .\dist\OKOSetup.exe, .\dist\manifest.json -Destination (Join-Path $cutover 'new-package')
$state | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath (Join-Path $cutover 'state.json') -Encoding UTF8
Write-Host "Verified backup: $cutover"
```

Keep that folder and `state.json`. It contains private paths and registry information and must remain outside Git. The existing profile and prompt sources have only been copied.

## 3. Disable and quarantine the legacy suite

```powershell
Assert-OfficeClosed
# Stop if a previous clean-room install needs its own backup/reconciliation.
foreach ($addIn in $manifest.AddIns) {
    if (Test-Path -LiteralPath ('HKCU:\' + $addIn.OfficeSubKey)) {
        throw 'A clean-room suite registration already exists. Reconcile it before using this first-cutover runbook.'
    }
}
foreach ($file in $state.Files | Where-Object Template) {
    $resolvedSource = [IO.Path]::GetFullPath($file.Source)
    if ($resolvedSource -notin $templates) { throw 'Unexpected template source.' }
    $destination = Join-Path $cutover ('quarantine\' + [IO.Path]::GetFileName($file.Source))
    if (-not [IO.Path]::GetFullPath($destination).StartsWith([IO.Path]::GetFullPath($cutover).TrimEnd('\')+'\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Unsafe quarantine target.' }
    Move-Item -LiteralPath $file.Source -Destination $destination
}
foreach ($value in $state.ExcelOpen) { Remove-ItemProperty -LiteralPath $excelOptions -Name $value.Name }
foreach ($entry in $state.Registry) {
    if ($entry.Key -eq $legacyOutlookKey) { Set-ItemProperty -LiteralPath $entry.Key -Name LoadBehavior -Value 0 }
    else { Set-ItemProperty -LiteralPath $entry.Key -Name AutoLoad -Value 0 }
}

# Migrate legacy custom prompts only where a newer user-side prompt does not already exist.
if ($legacyDll) {
    New-Item -ItemType Directory -Path $userPrompts -Force | Out-Null
    foreach ($file in Get-ChildItem -LiteralPath (Split-Path $legacyDll) -Filter 'Prompt_*.txt' -File) {
        $destination = Join-Path $userPrompts $file.Name
        if (-not (Test-Path -LiteralPath $destination)) { Copy-Item -LiteralPath $file.FullName -Destination $destination }
        elseif ((Get-FileHash -LiteralPath $destination).Hash -ne (Get-FileHash -LiteralPath $file.FullName).Hash) {
            Write-Host ('Kept existing user prompt; compare against backup: ' + $file.Name)
        }
    }
}
```

Do not move `PERSONAL.XLSB`, unrelated startup templates, third-party add-ins, or the external profile. The legacy Outlook DLL stays at its existing location with its Office load entry disabled. Its ProgID differs from the four new ProgIDs. Resolve differing prompt versions before testing those commands; the user-side file takes precedence.

## 4. Install per user

```powershell
Assert-OfficeClosed
.\scripts\install.ps1
if ($LASTEXITCODE -ne 0) { throw 'Installation failed. Use section 7 before reopening Office.' }
# Alternative: .\dist\OKOSetup.exe --install
$installed = Join-Path $env:LOCALAPPDATA 'OKO\bin'
foreach ($addIn in $manifest.AddIns) {
    $registration = Get-ItemProperty -LiteralPath ('HKCU:\' + $addIn.OfficeSubKey)
    if ($registration.LoadBehavior -ne 3) { throw ('Unexpected LoadBehavior: ' + $addIn.HostKey) }
    $class = Get-ItemProperty -LiteralPath ('HKCU:\Software\Classes\CLSID\' + $addIn.Clsid + '\InprocServer32')
    $dll = Join-Path $installed $addIn.DllFileName
    if (([Uri]$class.CodeBase).LocalPath -ne $dll) { throw ('Incorrect CodeBase: ' + $addIn.HostKey) }
    $expected = $manifest.Files | Where-Object FileName -eq $addIn.DllFileName
    if ((Get-FileHash -LiteralPath $dll -Algorithm SHA256).Hash -ne $expected.Sha256) { throw ('Installed hash mismatch: ' + $addIn.HostKey) }
    [pscustomobject]@{ Host=$addIn.HostKey; ProgID=$addIn.ProgId; LoadBehavior=$registration.LoadBehavior; Signature=(Get-AuthenticodeSignature -LiteralPath $dll).Status }
}
$profileBackup = $state.Files | Where-Object Source -eq $profile
if ($profileBackup -and (Get-FileHash -LiteralPath $profile).Hash -ne $profileBackup.Hash) { throw 'The external profile changed.' }
$cutoverStarted = Get-Date
```

Expect four unsigned host DLLs (`NotSigned`) plus shared Core/ComInterop dependencies. `LoadBehavior=3` and matching hashes establish registration, not successful loading.

## 5. Confirm startup and enterprise-policy compatibility

Open each host normally, one at a time, using disposable files. In **File > Options > Add-ins**, confirm the correct `OKO.<Host>AddIn` is active, connected, and represented by one Ribbon. Confirm the legacy Ribbon does not also appear. Exercise a command in every host. Optionally inspect `Application.COMAddIns.Item("OKO.ExcelAddIn").Connect` and the corresponding Word, PowerPoint, and Outlook entries from an already-open host; it must be `True`.

For Word/Excel/PowerPoint, inspect **Trust Center > Add-ins**. A requirement for a trusted publisher can prevent unsigned DLLs from loading; managed settings need an approved IT deployment/signing decision. Do not treat macro trusted locations as proof that a COM add-in is permitted. See [Microsoft's add-in settings](https://support.microsoft.com/en-us/office/add-ins/view-manage-and-install-add-ins-for-excel-powerpoint-and-word).

For Classic Outlook, check **File > Slow and Disabled COM Add-ins** and **Options > Add-ins > Manage: Disabled Items**. Record any disabled entry or startup delay. Review the current user's `HKCU\Software\Microsoft\Office\16.0\Outlook\Resiliency` branch without deleting it or changing global thresholds. [Outlook Event ID 45](https://learn.microsoft.com/en-us/microsoft-365-apps/outlook/performance/log-entries-for-add-ins) records connected add-ins and their boot times when logging is enabled:

```powershell
Get-WinEvent -FilterHashtable @{LogName='Application'; Id=45; StartTime=$cutoverStarted} -ErrorAction SilentlyContinue |
    Where-Object ProviderName -match 'Outlook' | Select-Object TimeCreated,Id,Message

$channels = @(
    'Microsoft-Windows-CodeIntegrity/Operational',
    'Microsoft-Windows-AppLocker/EXE and DLL',
    'Microsoft-Windows-AppLocker/MSI and Script'
)
foreach ($channel in $channels) {
    Get-WinEvent -FilterHashtable @{LogName=$channel; StartTime=$cutoverStarted} -ErrorAction SilentlyContinue |
        Where-Object { $_.Message -match '\bOKO\b' } |
        Select-Object TimeCreated,Id,ProviderName,Message
}
```

[App Control events](https://learn.microsoft.com/en-us/windows/security/application-security/application-control/app-control-for-business/operations/event-id-explanations) distinguish enforced blocks (3077) from audit-only findings (3076). [AppLocker events](https://learn.microsoft.com/en-us/windows/security/application-security/application-control/app-control-for-business/applocker/using-event-viewer-with-applocker) distinguish blocked EXE/DLL loads (8004) from audit findings (8003). Ask IT to correlate all four host DLLs, both shared DLLs, the installer, and any relevant Intune policy. Missing/inaccessible logs alone do not establish permission. Successful normal startup and command execution in all four hosts, with no relevant enforced block, are the practical acceptance evidence. Do not disable WDAC/AppLocker/Intune or broadly allow user-writable directories.

## 6. Disposable smoke tests

Use local files under `$cutover\smoke`. Use synthetic content, one unsent HTML draft with empty To/Cc, and a harmless text attachment. Never click Send or place test mail in a live Outbox.

| Host | Acceptance checks |
|---|---|
| Excel | One Ribbon; built-in right-click controls remain. Test padded positive/negative/zero/text formats, `Percent` on both Home and `OKO` tab faces (`0.00%` → `0%` → `0.0%`), `b`/`bn` billions toggle, currency/minus/DR-CR/arrows/bps, suffix case/spacing, click-toggle reset when clicking to another cell, and `Copy sheet and cell reference` (both single-quotes ON/OFF toggle in `Tools > Advanced` and Ctrl+selected multi-area / grouped-sheet references). Test `Cell Paint` (`Cell Fill` and `Fill + Text` on `OKO` tab and `Home > More`) from an Excel Table / styled cell and a No-Fill cell onto another cell on next click, verifying auto-disarm and untouched text colour in `Cell Fill` mode. Verify OKO Formats buttons stay enabled on startup, the first-click `OKO Formats` mode prompt, `Finance Silent (Ctrl+1)` (49 custom formats including `bn`, zero Cell Styles, untouched palette), and `Finance Styles (__*)` (26 `__` styles). Run `Insert model styles` using a changed Normal font/size; test the colour-source dialog (`Overwrite Page Layout > Colors`, `Adopt workbook colours`, `OKO colours on styles only`), inspect four borders, confirm Excel's 15 overlapping built-in styles + 27 `_` styles update and any legacy `A_*` styles migrate cleanly. Run `Apply Brand to Built-in Styles` (19 built-in styles), edit underline, then run `Restore Built-in Excel Styles` and confirm styles and any overwritten theme restore cleanly. Test basis-point conversion both ways and inspect recovery rows. Install all 29 picker entries, omitted parameters, zero/error materiality cases, both supplied forecast timelines, and rolling functions. Test 5-step `Flags` and `Colour Scale` cycles, eight-column `Show Names` values/scopes, protected in-use `Remove Names`, prefix collisions, and quoted-sheet `Embed Names` with recovery. |
| Word | Reset bullets to `0/0.1` cm (`Reset 0/0.1`, `Bullet ±0.1`, `Gap ±0.1`); test below/at 0.15 cm separators, `Gap -0.1` floor, font, `Profile default`, and `Off`. Test grouped text boxes, whole-table/cell margins, merged and final-cell cleanup, and live alignment in `Paragraph & Alignment` after changing the horizontal button. Test template-free `Copy Format` / `Paste Format`, `Table Presets` (save to toolbar, apply, manage), and `Set Default` (All programs vs Word-only) including distinct Total Row & First Column detection. Test one-shot `Cell Fill` and `Fill + Text` inside a styled table (verifying single-cell auto-paste on next click, single-step Undo, auto-disarm, and clean cancel when clicking outside the table). Convert ordinary and header/text-box amounts beside a field; check that field code/result and main-story text remain intact. Check `Format Pane` and dynamic `Time (<zone>)`. |
| PowerPoint | Test groups, whole-table/final-cell and selected-cell cleanup with a neighbouring table untouched. Select a later paragraph and run bullet `Reset 0/0.1` / `Off`; earlier paragraphs must remain unchanged. Check `TextRange2`, legacy text, and ruler positions, live anchor cycling, `Format Pane`, dynamic `Time (<zone>)`, template-free cross-host `Copy Format` / `Paste Format`, `Table Presets`, and `Set Default` (including tables copied from Word or Outlook), plus one-shot `Cell Fill` and `Fill + Text` (single-cell auto-paste on next click, auto-disarm, and clean cancel when clicking outside a cell). |
| Classic Outlook | Test a newly created, **unsaved** synthetic HTML draft (empty To/Cc, before pressing Ctrl+S) to confirm `Paste & Format`, `Paste Overwrite`, `Format Selection`, template-free `Table Tools` (`Copy Format`, `Paste Format`, `Table Presets`, `Set Default`), one-shot `Cell Fill` / `Fill + Text` (verifying single-cell auto-paste, auto-disarm, and clean cancel when switching to another compose window), Approval, and detached Prompt export work without saving, moving, or sending the source draft; then save to Drafts and re-verify. Test Inspector and inline formatting twice, with numbered lists, hyperlinks, sign-off/name, table, and attachment. Test `Fixed layout`, `Cell indents 0`, and the Compose `Font` layout (`ClearFormatting` large next to `Draft Formatting`, `ChangeCaseGallery` under `FontSize`). Confirm `Approval` and `Safe Reply All` (Explorer + Reading windows, absent from Compose) create separate unsent drafts with the non-send Bcc guard (`donotsend`) and preserve the source; confirm `Approval` removes your own address from proposed Cc. Test received-mail Forward approval using harmless existing mail only if suitable. Test `Load Prompts` (`.txt`/`.md` load & reset to built-in default) and detached `.msg` Prompt exports. Save an inline draft, test `Save Folder` (standard Windows folder picker including OneDrive navigation, Cancel preservation, and `Reset to Downloads`), ` (2)` collisions, Show in Explorer for single/batch/moved files, and rejection of a deleted export folder. Test `Copy Details` (`UTC` / `Zulu (UTC)` / configured time zone; shared Sent Items store if available) and on-demand `Clear Taskbar Badge`. Switch folders/selections and start/close an inline reply to check Ribbon refresh. |
| Profile Colours | Confirm actual external palette/labels (`Text`/`Fill` checkboxes inline inside `Profile Colours` across all 4 hosts), model/link colours, table colours, greeting/approval colour, and font defaults. Close a host, launch it from a shell with `OKO_PROFILE_PATH` pointing to an external disposable INI copy, append one invalid optional colour, and confirm `Profile Colours` stays available with that key's fallback. Set `OKO_DATA_DIR` to a disposable local folder for this probe. Remove the two environment variables and restart the host afterwards. Never edit the original profile for this test. |

Outbox/submitted-message, inaccessible-store, and transport-specific tests belong in a separate offline test profile/VM with no live transport. Do not queue mail in your work mailbox to test a blocker. These cases and Exchange/shared-store behaviour remain unverified unless actually exercised. Discard all test drafts and close disposable documents without saving over any real file.

## 7. Fast rollback

Close all four hosts manually. If using a new PowerShell session, set `$cutover` to the verified backup folder from section 2 and `$repo` to the checkout before running this block.

```powershell
$ErrorActionPreference = 'Stop'
if (Get-Process EXCEL,WINWORD,POWERPNT,OUTLOOK -ErrorAction SilentlyContinue) { throw 'Close Office before rollback.' }
$state = Get-Content -LiteralPath (Join-Path $cutover 'state.json') -Raw | ConvertFrom-Json
Set-Location -LiteralPath $repo
.\scripts\uninstall.ps1
if ($LASTEXITCODE -ne 0) { throw 'Uninstall failed. Use the blocked-installer fallback below before restoring the legacy Ribbon.' }
# Do not pass -PurgeSettings. Preserve the roaming profile and user-side prompts.

$allowedTemplates = @(
    (Join-Path $env:APPDATA 'Microsoft\Excel\XLSTART\OKO_Office_Formater_Excel.xlam'),
    (Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\OKO_Office_Formater_Word.dotm'),
    (Join-Path $env:APPDATA 'Microsoft\AddIns\OKO_Office_Formater_PowerPoint.ppam')
)
foreach ($file in $state.Files | Where-Object Template) {
    if ([IO.Path]::GetFullPath($file.Source) -notin $allowedTemplates) { throw 'Unexpected restore target.' }
    Copy-Item -LiteralPath $file.Backup -Destination $file.Source -Force
    if ((Get-FileHash -LiteralPath $file.Source).Hash -ne $file.Hash) { throw 'Restored template hash mismatch.' }
}
foreach ($entry in $state.Registry) {
    & reg.exe import $entry.Backup
    if ($LASTEXITCODE -ne 0) { throw 'Legacy registration restore failed.' }
}
$excelOptions = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
foreach ($value in $state.ExcelOpen) {
    New-ItemProperty -LiteralPath $excelOptions -Name $value.Name -Value $value.Value -PropertyType $value.Kind -Force | Out-Null
}
foreach ($file in $state.Files | Where-Object { -not $_.Template -and $_.Source -eq $state.LegacyDll }) {
    if (-not (Test-Path -LiteralPath $file.Source) -or (Get-FileHash -LiteralPath $file.Source).Hash -ne $file.Hash) {
        Copy-Item -LiteralPath $file.Backup -Destination $file.Source -Force
    }
}
Write-Host 'Legacy templates and load registrations restored. Profile and custom prompts were retained.'
```

If endpoint control blocks the installer itself, first disable only the four new Office load entries with the frozen manifest:

```powershell
$manifest = Get-Content -LiteralPath (Join-Path $cutover 'new-package\manifest.json') -Raw | ConvertFrom-Json
foreach ($addIn in $manifest.AddIns) {
    $key = 'HKCU:\' + $addIn.OfficeSubKey
    if (Test-Path -LiteralPath $key) { Set-ItemProperty -LiteralPath $key -Name LoadBehavior -Value 0 }
}
```

Then run the template/legacy-registration restoration portion above, leaving the original profile and customised prompts in place. This fallback disables the new suite but does not claim a complete uninstall; IT must complete removal through an approved route. Do not manually delete unrelated CLSIDs or Resiliency entries. If policy forces either suite to load, stop reopening Office until IT resolves that policy conflict.

Reopen each host and verify the legacy Ribbon works, the new Ribbon is absent, and profile/prompt customisations are available. Keep local backups until the replacement has completed your acceptance checks.
