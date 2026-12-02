# Okely Office

Okely Office is a clean-room Windows desktop productivity and formatting suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

## Supported Office Versions

- **Operating System:** Windows 10 (1903 or later) and Windows 11 (x64 or x86)
- **Runtime:** `.NET Framework 4.8` (pre-installed on supported Windows 10/11 — no additional runtime or VSTO installation required)
- **Desktop Office Hosts (64-bit and 32-bit):**
  - Microsoft 365 Apps for desktop (Windows)
  - Office 2024 / Office 2021 / Office 2019 desktop (Windows)
  - **Classic Outlook** (`OUTLOOK.EXE`) for Windows *(New Outlook web shell does not support COM Add-ins or `WordEditor`)*
  - *Excel Lambda Library (`Add Names` / `Tax Review`)* requires Microsoft 365 Excel supporting `LAMBDA`, `LET`, `MAP`, `BYROW`, `BYCOL`, `XLOOKUP`, `XMATCH`, `TEXTSPLIT`, and `REGEXTEST`.

## Architecture Overview

Okely Office uses a single, maintainable architecture across all four hosts: **per-user `.NET Framework 4.8` AnyCPU COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`)** backed by a pure, Office-independent domain library (`OkelyOffice.Core`).

- **No macro-enabled templates (`.dotm`, `.xlam`, `.ppam`):** Word runs as a native application-level COM add-in (`OkelyOffice.WordAddIn`), avoiding Trust Center macro prompts and `Normal.dotm` changes.
- **No PIA or VSTO dependencies:** COM interop interfaces are self-contained (`OkelyOffice.ComInterop`) and host calls use version-agnostic automation, so builds succeed even without Office PIAs and binaries load cleanly across Office 2019–365 (x64 and x86).
- **Per-user installation (`HKCU` only):** Requires no administrator rights and never alters existing Office installations, other add-ins, user mail profiles, or security policies.

See [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for full architectural rationale, Classic Outlook API verification, and component boundaries, and [docs/CONTROL-COVERAGE.md](docs/CONTROL-COVERAGE.md) for the complete control-by-control coverage record.

## Quick Start

### Build from Source

Prerequisites: Windows with Visual Studio 2022/2026 or Visual Studio Build Tools (`MSBuild.exe`) and `.NET Framework 4.8`.

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build.ps1
```

Build outputs are placed in `dist/`:
- `dist\OkelyOfficeSetup.exe` — Single-file Windows installer (GUI + CLI + `--validate` validation-only mode)
- `dist\OkelyOffice-1.0.0-portable.zip` — Portable binary bundle with `manifest.json`
- `dist\manifest.json` — SHA-256 checksums and COM registration manifest

### Validate (Read-Only) & Clean-Room Audit

Run read-only package validation and audit source + binaries + archives for metadata, branding, secrets, or local paths:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\validate.ps1
```

Or run the standalone installer directly in validation-only mode (makes zero filesystem or registry changes):

```powershell
.\dist\OkelyOfficeSetup.exe --validate
```

### Install & Uninstall

Install per-user (defaults to `%LOCALAPPDATA%\OkelyOffice\bin` and registers `HKCU` keys for Excel, Word, PowerPoint, and Classic Outlook):

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
# Or launch the interactive GUI:
.\dist\OkelyOfficeSetup.exe
```

Uninstall cleanly (removes only Okely Office binaries and `HKCU` keys; preserves all other add-ins and Office settings):

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1
```

### Run Tests

```powershell
# Unit tests only (fast, no Office dependency)
powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1

# Unit tests + Desktop Office integration tests (disposable temp install & settings)
powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1 -Integration

# Include live Classic Outlook MAPI tests against a disposable Outlook profile
powershell -ExecutionPolicy Bypass -File .\scripts\test.ps1 -Integration -OutlookProfile "OkelyDisposableTest"
```

See [docs/TESTING.md](docs/TESTING.md) for detailed test matrices and manual disposable-profile steps.

## Optional External Profile Configuration (`profile.json` or `OfficeProfile.ini`)

Okely Office ships with clean, neutral defaults and hides Brand Mode, Brand Colours, `Profile default` bullets, and `Profile Quick Styles` until a valid external profile is installed. To enable a custom palette, labels, preferred mail/table styling, bullet geometry preset, or Excel Quick Styles:

- Copy [docs/profile.example.json](docs/profile.example.json) to `%LOCALAPPDATA%\OkelyOffice\profile.json`, **or**
- Place an `OfficeProfile.ini` (`Schema=1`) file in `%APPDATA%\Okely\OfficeFormaters\OfficeProfile.ini` (or `%LOCALAPPDATA%\OkelyOffice\OfficeProfile.ini`), **or**
- Set the `OKELY_OFFICE_PROFILE_PATH` environment variable.

Invalid or missing profiles fall back safely to the built-in neutral defaults without impairing any core command.

## Editable Outlook Prompt Templates

Classic Outlook prompt exports (`Respond`, `Review draft`, `Change draft`) read editable plain-text templates (`Prompt_Email.txt`, `Prompt_Review_Draft.txt`, `Prompt_Change_Draft.txt`, `Prompt_Approval.txt`) installed alongside `OkelyOffice.Outlook.dll` (and overridable per-user in `%LOCALAPPDATA%\OkelyOffice\Prompts\`). Every exported `.msg` wraps the email source in an explicit `BEGIN/END UNTRUSTED EMAIL SOURCE` boundary while preserving embedded attachments and leaving the source email untouched.
