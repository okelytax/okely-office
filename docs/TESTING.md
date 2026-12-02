# Testing & Verification Guide

Okely Office separates verification into four distinct, repeatable stages:

1. **Pure Unit Tests (`OkelyOffice.Tests.exe`)** — Fast, zero-Office-dependency tests validating every domain engine in `OkelyOffice.Core`.
2. **Windows Release Compilation (`scripts\build.ps1`)** — Deterministic MSBuild compilation with `/pathmap` and single-file installer packaging (`dist\OkelyOfficeSetup.exe` and `dist\OkelyOffice-1.0.0-portable.zip`).
3. **Validation-Only Mode & Clean-Room Audit (`scripts\validate.ps1`)** — Runs `dist\OkelyOfficeSetup.exe --validate` (read-only) and scans source files, compiled binaries, and packaged archives for absolute development-machine paths, personal metadata, company branding, tenant IDs, sensitivity labels, and secrets.
4. **Desktop Office Integration Tests (`scripts\test.ps1 -Integration`)** — Installs into a disposable temporary directory, redirects settings via `OKELY_OFFICE_DATA_DIR`, runs automated COM acceptance tests against desktop Excel, Word, PowerPoint, and Classic Outlook (where a disposable MAPI profile is provided), uninstalls cleanly, and verifies pre-existing HKCU Office add-in registrations are byte-for-byte unchanged.

## Running Each Stage

```powershell
# 1. Build Release binaries + installer
powershell -ExecutionPolicy Bypass -File .\scripts\build.ps1

# 2. Run pure unit tests
powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1

# 3. Run validation-only installer check + clean-room audit
powershell -ExecutionPolicy Bypass -File .\scripts\validate.ps1

# 4. Run desktop Office integration tests (Excel, Word, PowerPoint, Outlook WordEditor)
powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1 -Integration
```

## Remaining Manual Verification for Classic Outlook (Disposable Profile)

To verify the full interactive Classic Outlook MAPI surfaces without touching any live mail account:

1. Open **Control Panel → Mail (Microsoft Outlook) → Show Profiles → Add…** and create an offline disposable profile named `OkelyDisposableTest` backed by a local `.pst` file (no live email account).
2. Run the automated Classic Outlook integration tests against that profile:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1 -Integration -Hosts outlook -OutlookProfile "OkelyDisposableTest"
   ```
3. For manual UI walkthroughs inside the disposable profile:
   - Open a standalone HTML compose window and an inline reply simultaneously; verify **Paste & Format**, **Format Selection**, **Approval** (blank To/Cc/Bcc + regular & inline attachments copied + original untouched), **Review draft**, and **Change draft** stay strictly isolated to the clicked window.
   - Verify **Paste & Format** and **Format Selection** refuse plain-text drafts and sent/received mail in Reading windows.
   - Verify **Save Email**, **Subject** (cancel leaves source unchanged), and **Save Folder** (resets to redirected Downloads on next Outlook restart) with Unicode subjects and filename collision handling.
   - Create synthetic timed, all-day, and recurring calendar appointments; verify **Meeting time**, **Organiser + day**, **Organiser + time**, and **Zulu time (UTC)** synchronization across Mail, Calendar, and Appointment tabs, including refusal on a recurring series master without overwriting clipboard contents.
4. Remove the disposable profile when finished via **Control Panel → Mail → Show Profiles → Remove**.
