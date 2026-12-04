# Okely Office

**Okely Office** is a free, open-source Windows formatting and productivity add-in suite for **Microsoft Excel**, **Microsoft Word**, **Microsoft PowerPoint**, and **Classic Microsoft Outlook**.

It runs **100% locally on your Windows PC**, needs **no administrator rights**, makes **no internet or telemetry calls**, and adds one clean **Okely Office** tab to each desktop Office app.

---

## What It Does

- **Excel** — One-click accounting/finance number formats (scaled `k`/`m`/`b`, currency, parentheses, DR/CR, movement arrows, basis points), 26 number-only finance styles (`__*`) followed by 25 financial-model cell styles (`_*`), reversible Profile Quick Styles, native conditional formats, a 29-entry `LAMBDA` formula library, and an editable 63-row Australian Tax Review helper table.
- **Word** — Clean bullet spacing (`0/0.1 cm` reset, fine margin/gap nudges, profile preset), table and text-box cell margins, table cleanup (preserving lists), field-safe currency amount conversion (e.g. `$1,250,000` → `$1.3m`), alignment controls, and cross-document table style copy/paste.
- **PowerPoint** — Shape and table cell margins, bullet ruler positioning, alignment cycling, table cleanup, and shape/table formatting copy/paste across selected shapes, tables, or slides.
- **Classic Outlook** — Draft formatting (`Paste & Format` and `Format Selection` with executive table styling and single-step Undo), safe **Approval** draft preparation (always creates a separate unsent draft with a `donotsend` Bcc guard), detached `.msg` **Prompt Exports** with untrusted-source boundaries and attachment verification, **Save Email** with ISO timestamps, and UTC/local **Copy Details**.

---

## Excel Home shortcuts and style ordering

The compact **Home > Okely Formats** group includes direct Thousands, Millions, Unscaled, Decimals, Date, Negatives, Currency, and Zeros controls, plus Alignment and More menus. **Home > Okely Tools** adds Flags, Colour Scale, Clear All, Add Names, Tax Review, Finance, Prepare and Save, and Gridlines. These reuse the full tab's commands; Prepare and Save saves the active workbook.

Load **Finance** for 26 number-only `__` styles and **Load Model Styles** for 25 `_` styles. Excel's native alphabetical ordering places double underscores first, so financial formats precede model styles within this suite. For example: `__0.00`, `__0.0m`, then `_H1`, `_Input`. Unrelated custom styles retain Excel's own ordering. Existing `A_` and `Z_` styles and cells using them are preserved. Saved legacy/custom model prefixes remain supported; loading the new model family switches subsequent role shortcuts to `_` without renaming old styles. The unprefixed option is unchanged.

The **Okely Office** tab uses Office's default appended position. It does not overwrite a customised ribbon order or reposition tabs loaded later by another add-in. To move it to the far right in an existing Excel setup, use **File > Options > Customize Ribbon**, select **Okely Office**, and use **Move Down**. Do not reset all ribbon customisations.

See [Microsoft's tab-position specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-customui/141f881c-a5a4-473f-9449-55d3d36579ed) and [Excel's alphabetical style collection](https://learn.microsoft.com/en-us/office/vba/api/excel.style).

## Easy Install (No Technical Knowledge Required)

You do **not** need Git, Visual Studio, PowerShell, or administrator rights to install Okely Office.

### 1. Download the Installer
Go to the **[Releases](../../releases)** page on GitHub and download **`OkelyOfficeSetup.exe`** from the latest release.

> **Using a work laptop?** Because `OkelyOfficeSetup.exe` is an unsigned open-source installer, Windows SmartScreen or your IT endpoint policy may warn or block it. If SmartScreen shows *"Windows protected your PC"*, click **More info → Run anyway** (or ask your IT team to review the source code and `SHA256SUMS.txt` first; never bypass corporate security policies).

### 2. Close Microsoft Office
Close all open windows of **Excel**, **Word**, **PowerPoint**, and **Classic Outlook**.

### 3. Run the Installer
1. Double-click **`OkelyOfficeSetup.exe`**.
2. Leave the default install folder and host checkboxes as they are (or untick any Office app you do not want).
3. Click **Install**.
4. Wait for `[OK] Mutation journal committed cleanly.` in the log box, then close the installer.

### 4. Reopen Office
Open Excel, Word, PowerPoint, or Classic Outlook. You will see the new **Okely Office** tab on the Ribbon!

---

## Customise with Your Company's Colours & Writing Style (Optional — 3 Minutes)

By default, Okely Office uses a clean **Neutral** colour palette and hides Brand Colour buttons so it stays completely generic.

Want Okely Office to match your organisation's brand palette, fonts, bullet spacing, and writing style?

1. Open our ready-to-use **[Work AI / LLM Brand Profile Prompt](docs/CREATE-BRAND-PROFILE-PROMPT.md)**.
2. Copy the prompt into your **work AI assistant** (ChatGPT Enterprise, Copilot, Claude, or Gemini) and attach your brand guidelines, writing guide, or company website.
3. Save the generated JSON as **`profile.json`**.
4. Open **`OkelyOfficeSetup.exe`**, click **Import Brand Profile (.json)...**, pick your `profile.json`, and restart Office!

You can also inspect [docs/profile.example.json](docs/profile.example.json) to edit a profile by hand (legacy roaming `OfficeProfile.ini` with `Schema=1` is also supported). Your profile stays strictly local on your computer (`%LOCALAPPDATA%\OkelyOffice\profile.json`) and is never uploaded to GitHub.

**Reinstalling an existing setup?** External profiles and customised prompts are preserved. A valid existing profile can automatically restore your organisation's colour labels and swatches after reinstalling the generic suite. A computer without a valid external profile uses the neutral defaults. See [profile discovery and clean reinstalls](docs/WINDOWS-CUTOVER.md#external-profiles-and-clean-reinstalls).

---

## How to Uninstall or Reset

- **Remove your custom brand profile:** Open `OkelyOfficeSetup.exe` → click **Reset Brand Profile to Neutral** → restart Office.
- **Uninstall Okely Office completely:** Close Office, then either open `OkelyOfficeSetup.exe` → click **Uninstall**, or go to **Windows Settings → Apps → Installed apps → Okely Office → Uninstall**.

Uninstalling removes only Okely Office's own files and per-user (`HKCU`) registrations; your documents, emails, Office settings, and other add-ins are never touched.

---

## System Requirements

- **Windows 10 (1903 or later)** or **Windows 11** (64-bit or 32-bit; `.NET Framework 4.8` is already built into Windows).
- **Desktop Microsoft Office for Windows:** Microsoft 365 Apps, Office 2024, Office 2021, or Office 2019.
- **Outlook features require Classic Outlook (`OUTLOOK.EXE`).** Microsoft's web-based *New Outlook* does not support desktop COM add-ins or `WordEditor`.
- **Excel `LAMBDA` Library / Tax Review** requires Microsoft 365 Excel (`LAMBDA`, `LET`, `MAP`, `BYROW`, `BYCOL`, `XLOOKUP`, `XMATCH`, `TEXTSPLIT`, `REGEXTEST`).

---

## Privacy, License, AI Disclosure & Credits

- **License:** Released under the **[MIT License](LICENSE)**.
- **AI / Open-Source Transparency:** See **[ACKNOWLEDGMENTS.md](ACKNOWLEDGMENTS.md)** for full disclosure of LLM/AI assistance during development, confirmation of **zero third-party runtime dependencies**, credited Microsoft/ECMA/W3C specifications, and our clean-room IP boundary.
- **Local-only & Safe by Design:** Zero network calls, zero telemetry, zero automatic email sending (`donotsend` Bcc guard on Approval drafts, fail-closed Outbox/submitted-message protection), and zero macro-enabled templates (`.xlam`/`.dotm`/`.ppam`).

---

## For Developers & IT Administrators

Okely Office is built as four **per-user `.NET Framework 4.8` AnyCPU COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`)** with **zero PIA**, **zero VSTO**, and **zero NuGet dependencies**, backed by a pure Office-independent core library (`OkelyOffice.Core`) and a single-file transactional installer (`OkelyOfficeSetup.exe`).

### Build, Test, and Audit from Source

Prerequisites: Windows, `.NET Framework 4.8`, and Visual Studio Build Tools / MSBuild (or a .NET SDK via `-DotNetPath`).

```powershell
# 1. Build all 4 COM add-ins, tests, portable ZIP, manifest.json, and OkelyOfficeSetup.exe
.\scripts\build.ps1

# 2. Run unit tests + safe adapter/package regressions + validator regressions (no install or Office startup)
.\scripts\test.ps1 -Integration

# 3. Run read-only installer validation and clean-room audit (source, binaries, ZIP, embedded installer payload)
.\dist\OkelyOfficeSetup.exe --validate
.\scripts\validate.ps1
```

### Installer CLI Options

```powershell
.\dist\OkelyOfficeSetup.exe --validate                    # Read-only pre-flight (zero file/registry writes)
.\dist\OkelyOfficeSetup.exe --install                     # Per-user HKCU install into %LOCALAPPDATA%\OkelyOffice\bin
.\dist\OkelyOfficeSetup.exe --status                      # Show registered hosts and active Brand Profile
.\dist\OkelyOfficeSetup.exe --import-profile profile.json # Validate & import a brand profile JSON/INI
.\dist\OkelyOfficeSetup.exe --remove-profile              # Remove local profile.json
.\dist\OkelyOfficeSetup.exe --uninstall                   # Clean removal of Okely Office files and HKCU keys only
```

### Technical Documentation

- [Architecture & COM Design](docs/ARCHITECTURE.md)
- [Control-by-Control Feature Coverage](docs/CONTROL-COVERAGE.md)
- [Testing Modes, Safe Regressions & Live Acceptance](docs/TESTING.md)
- [Windows Cutover & Rollback Runbook](docs/WINDOWS-CUTOVER.md)
- [Acknowledgments, AI Disclosure & Third-Party Notices](ACKNOWLEDGMENTS.md)
