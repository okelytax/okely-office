# Acknowledgments, AI Disclosure, and Third-Party Notices

This document records the development transparency, third-party dependencies, credited public technical standards, and clean-room boundaries of **Okely Office**.

## 1. AI / Large Language Model (LLM) Assistance

Okely Office was developed with the assistance of Large Language Models (AI coding assistants) working under direct human specification, direction, architecture review, and verification. LLMs assisted with:

- Clean-room C# / `.NET Framework 4.8` implementation across the four Office host COM add-ins, shared core library, and standalone installer.
- Authoring deterministic unit tests, safe adapter fault-injection regressions, and clean-room validation scripts.
- Drafting and editing user guides, architecture notes, and cutover runbooks.

All requirements, behavioural boundaries, security/Outbox guards, and acceptance decisions remain under human review and responsibility.

## 2. Open-Source Software & Package Dependencies

Okely Office ships with **zero third-party open-source runtime packages or NuGet dependencies**.

All six shipping assemblies (`OkelyOffice.Core.dll`, `OkelyOffice.ComInterop.dll`, `OkelyOffice.Excel.dll`, `OkelyOffice.Word.dll`, `OkelyOffice.PowerPoint.dll`, `OkelyOffice.Outlook.dll`) and the single-file installer (`OkelyOfficeSetup.exe`) compile strictly against standard **Microsoft .NET Framework 4.8** Base Class Library assemblies included with Windows 10 and Windows 11:

- `Microsoft.CSharp`
- `System`, `System.Core`, `System.Drawing`, `System.IO.Compression`, `System.IO.Compression.FileSystem`, `System.Runtime.Serialization`, `System.Web.Extensions`, `System.Windows.Forms`, `System.Xml`, `System.Xml.Linq`

GitHub Actions automation (`.github/workflows/build-and-release.yml`) uses official GitHub-maintained actions (`actions/checkout`, `actions/upload-artifact`) and the GitHub CLI (`gh`) on `windows-latest`.

## 3. Credited Public Specifications, APIs, and Standards

Rather than copying third-party source code or bundling Primary Interop Assemblies (PIAs) or VSTO runtimes, Okely Office implements clean-room bindings against publicly documented platform interfaces and standards:

| Area | Public Specification / Standard Credited | Where Used |
|---|---|---|
| Office Add-in Extensibility & RibbonX | Microsoft Office `IDTExtensibility2`, `IRibbonExtensibility`, `IRibbonUI`, `IRibbonControl`, and Office `2009/07/customui` RibbonX XML schema | `src/OkelyOffice.ComInterop/OfficeComInterfaces.cs`, `src/OkelyOffice.*/Ribbon/*.xml` |
| Office COM Connection Points | Microsoft Excel `AppEvents` and Classic Outlook `ExplorersEvents` / `ExplorerEvents_10` DispIDs and `IConnectionPointContainer` / `IConnectionPoint` | `src/OkelyOffice.ComInterop/ComEventSink.cs`, `src/OkelyOffice.Excel/ExcelAppEventsSink.cs`, `src/OkelyOffice.Outlook/OutlookExplorerEventsSink.cs` |
| MAPI Message Timestamps & Detached Item Snapshots | Microsoft Open Specifications `[MS-OXPROPS]` (`PR_CLIENT_SUBMIT_TIME` `0x00390040`, `PR_MESSAGE_DELIVERY_TIME` `0x0E060040`) and Classic Outlook Object Model `.oft` (`CreateItemFromTemplate`), `.msg` (`OpenSharedItem`), and `Forward()` inline-CID preservation | `src/OkelyOffice.Outlook/OutlookCopyDetailsCommands.cs`, `src/OkelyOffice.Outlook/OutlookExportAndApprovalCommands.cs` |
| Office Open XML (OOXML) | ECMA-376 / ISO/IEC 29500 `WordprocessingML` Flat OPC style closure parsing and Excel `_xlfn.` / `_xlpm.` future-function formula prefixes | `src/OkelyOffice.Core/WordStyleXml.cs`, `src/OkelyOffice.Core/Excel/DefinedNameCatalog.cs` |
| Windows Shell & Clipboard Win32 APIs | Microsoft Win32 `SHGetKnownFolderPath` (`FOLDERID_Downloads`), `OpenClipboard` / `EmptyClipboard` / `SetClipboardData` / `CloseClipboard`, and message-only `HWND_MESSAGE` owner window pattern | `src/OkelyOffice.ComInterop/KnownFolderHelper.cs`, `src/OkelyOffice.ComInterop/ClipboardHelper.cs` |
| Colour Contrast Mathematics | W3C WCAG 2.1 relative luminance & contrast ratio formula and ITU-R BT.601 perceptual luma (`0.299 R + 0.587 G + 0.114 B`) | `src/OkelyOffice.Core/ColorPalette.cs` |
| Financial Modeling & Australian Tax Conventions | Publicly established financial modeling style conventions (accounting number formats, half-away-from-zero rounding, input/calculation/link visual hierarchy) and public Australian tax law terminology (ITAA 1997, ITAA 1936, AASB 16) | `src/OkelyOffice.Core/Excel/ModelStyleCatalog.cs`, `FinanceStyleCatalog.cs`, `DefinedNameCatalog.cs`, `TaxReviewCatalog.cs` |

## 4. Clean-Room & Intellectual Property Boundary

- Okely Office is an original, clean-room codebase licensed under the [MIT License](LICENSE).
- No employer branding, proprietary palettes, internal URLs, tenant identifiers, sensitivity labels, or confidential prompt text are included in this repository or its release packages.
- Any organisation-specific colours, labels, typography, or email prompt templates live strictly outside the repository as optional per-user files (`%LOCALAPPDATA%\OkelyOffice\profile.json`, `OfficeProfile.ini`, and `%LOCALAPPDATA%\OkelyOffice\Prompts\Prompt_*.txt`) created and controlled solely by each user.
- Every build can be audited with `.\scripts\validate.ps1` (including optional external `-DenyListPath` checks kept outside Git).
