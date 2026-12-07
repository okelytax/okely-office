# Okely Office Architecture

## 1. Architectural Choice

Okely Office is implemented as four **application-level native COM Add-ins** (`IDTExtensibility2` + `IRibbonExtensibility`) targeting `.NET Framework 4.8` (`AnyCPU`), backed by two shared internal libraries:

| Project | Role | Office COM Dependency |
|---|---|---|
| `OkelyOffice.Core` | Pure business logic: multi-section Excel number-format parser/transformer, 27 `_` model & 26 `__` finance style catalogs, 29+1 Excel defined-name catalog, 63-row Australian tax review regex catalogue (`TaxReviewCatalog`), formula transformer, workbook `#SubAddress` range-link URL builder, Perth/UTC civil-time service, JSON + `OfficeProfile.ini` loader, neutral palette & WCAG contrast engine, cm-to-pt & bullet geometry, host-specific alignment state machines, currency-amount converter, Outlook paragraph separator planner, smart numeric-column classifier, Unicode export naming, and editable prompt templates with untrusted-source boundaries. | **None** (100% unit-testable) |
| `OkelyOffice.ComInterop` | Zero-PIA COM interface definitions (`IDTExtensibility2`, `IRibbonExtensibility`, `IRibbonUI`, `IRibbonControl`), zero-PIA `ComEventSubscription` (`IConnectionPoint`) wrapper, `SameComIdentity` / two-pass COM shutdown collection helpers, Win32 message-only `NativeWindow` Unicode clipboard helper with retries, `SHGetKnownFolderPath(FOLDERID_Downloads)` resolver, and shared WinForms dialogs with dependency lock-in and automation hooks (paired with each host entry assembly's static `AssemblyResolve` bootstrapper). | Minimal Win32 / COM interfaces |
| `OkelyOffice.Excel` | Desktop Excel COM add-in (`ProgId: OkelyOffice.ExcelAddIn`), live `AppEvents` COM event hooks, RibbonX with Home `insertAfterMso="GroupNumber"` group and all 9 native `<contextMenus>`, workbook styles (`CustomDocumentProperties` prefix persistence + fresh temp-workbook `Excel Default`), native `IconSetCondition` (`xl3Flags`) & 3-stop `ColorScale` conditional formats, Lambda Library + 63-row Tax Review manager. Built-in context-menu controls are never hidden or modified. | Late-bound Excel COM |
| `OkelyOffice.Word` | Application-level Desktop Word COM add-in (`ProgId: OkelyOffice.WordAddIn`), RibbonX, `UndoRecord` grouping, table/text-box margins, bullet geometry, story-level field-protected currency conversion, table cleanup, and cross-document `OrganizerCopy` style transfer. | Late-bound Word COM |
| `OkelyOffice.PowerPoint` | Desktop PowerPoint COM add-in (`ProgId: OkelyOffice.PowerPointAddIn`), RibbonX with hidden-until-installed mirrored `TabHome` colours, `TextFrame2`/`TextRange2` cell and shape resolution, full-table iteration (1..Rows × 1..Columns), `StartNewUndoEntry`, and snapshot copy/paste. | Late-bound PowerPoint COM |
| `OkelyOffice.Outlook` | Classic Desktop Outlook COM add-in (`ProgId: OkelyOffice.OutlookAddIn`), live `Explorers`/`Explorer` COM event hooks, four surface-specific RibbonX definitions covering built-in tabs (`TabMail`, `TabCalendar`, `TabNewMailMessage`, `TabReadMessage`, `TabAppointment`, `TabRecurringAppointment`) plus `Okely Office` tabs, `WordEditor` draft formatting, detached `.oft`/`.msg` snapshot Approval (unsent drafts + forwarded mail, `[FOR REVIEW] RE:`, mandatory `donotsend` or configured non-empty Bcc guard, idempotency marker) & Prompt exports, and MAPI UTC Copy Details. | Late-bound Outlook + WordEditor COM |
| `OkelyOffice.Setup` | Single-file Windows installer (`OkelyOfficeSetup.exe`) embedding `Payload.zip` (6 DLLs + 3 editable `Prompt_*.txt` templates) and SHA-256 `manifest.json`, with transactional `MutationJournal` file & HKCU registry backup/rollback journaling, GUI, `--validate` (read-only), `--install`, `--uninstall`, `--status`, `--import-profile`, and `--remove-profile`. | None |

## 2. Why Native `.NET Framework 4.8` COM Add-ins (and Not Office.js, VSTO, or `.dotm`)

### Why Not Office.js Web Add-ins?
Office.js lacks the desktop APIs required across all four hosts:
- **Classic Outlook:** Office.js cannot access `Inspector.WordEditor` or `Explorer.ActiveInlineResponseWordEditor` (`Word.Document`) for native `UndoRecord` grouping, paragraph/list/sign-off/table border/cell padding/bullet manipulation; cannot embed native Word `idMso` Ribbon controls; cannot export native Unicode `.msg` files (`olMSGUnicode`) with inline attachments to a local session Downloads folder; cannot read store-aware Sent Items folder status across shared stores; and cannot open a separate unsent Approval draft preserving inline CID attachments.
- **Word:** Office.js cannot expose native Word formatting panes, full `ListTemplate.ListLevels` hanging-indent geometry, or field-splitting surgical edits grouped in one `UndoRecord`.
- **PowerPoint:** Office.js cannot control `TextFrame2` cell padding/insets, ruler bullet marker vs gap distances, cell borders, or slide-thumbnail bulk selection.
- **Excel:** Office.js cannot integrate `<contextMenus>` on Cell/Row/Column/List/PivotTable, toggle `DisplayGridlines`/`DisplayPageBreaks` across views, control `Workbook.Styles` `Include*` granularity reliably alongside native `CellStylesGallery`.

### Why Application-Level Word COM Add-in (No `.dotm` Required)?
The Word COM add-in (`OkelyOffice.WordAddIn`) implements the Word commands without any macro-enabled `.dotm` template:
- No `STARTUP\*.dotm` file, no `Normal.dotm` edits, and no VBA Trust Center macro prompts.
- Full access to `Selection`, `Range`, `Paragraphs`, `Tables`, `Cells`, `ListGalleries`, `ListTemplates`, `Fields`, `Shapes`, `TextFrame`, `CommandBars.ExecuteMso`, and `Application.UndoRecord`.
- Shares `OkelyOffice.Core` and `OkelyOffice.ComInterop` directly with the other three hosts.

### Classic Outlook API Verification
Before selecting this architecture, each Classic Outlook capability was verified against the official Classic Outlook COM Object Model:
- **Multi-window isolation:** Every Ribbon callback passes `IRibbonControl.Context`, yielding the exact invoking `Inspector` (`Class == 35`) or `Explorer` (`Class == 34`). Invoking-window isolation still requires the live multi-window acceptance checks.
- **Compose & Inline Reply editors:** `Inspector.WordEditor` (when `EditorType == olEditorWord`) and `Explorer.ActiveInlineResponseWordEditor` expose the live `Word.Document` editor, supporting `UndoRecord`, `PasteAndFormat`, `Tables`, `Borders`, `ListFormat`, `Hyperlinks`, and `Shading`.
- **Native Font & Paragraph controls:** Classic Outlook RibbonX supports official `idMso` controls (`Font`, `FontSize`, `Bold`, `Italic`, `UnderlineGallery`, `BulletsGalleryWord`, `NumberingGalleryWord`, `MultilevelListGallery`, `ParagraphMarks`, `FontDialog`, `ParagraphDialog`, etc.) with native checked/mixed states.
- **Unicode `.msg` export & attachments:** `MailItem.SaveAs(path, olMSGUnicode)` preserves Unicode subjects, HTML bodies, and regular + inline CID attachments inside one `.msg` file. Detached Approval and Prompt drafts likewise preserve inline CID attachments natively by snapshotting via `.oft` (`SaveAs(..., olTemplate)` + `CreateItemFromTemplate`), `.msg` (`OpenSharedItem`), and `MailItem.Forward()`.
- **Store-aware Sent detection & Calendar rules:** `Parent.Store.GetDefaultFolder(olFolderSentMail).EntryID` identifies sent-folder copies accurately across primary and shared stores; `AppointmentItem.RecurrenceState` distinguishes recurring series masters (`olApptMaster == 1`, rejected) from specific occurrences (`olApptOccurrence == 2`, `olApptException == 3`, accepted).
- **Outlook Resiliency compliance:** The controller is initialised lazily to reduce connection work. Measure actual startup time and check Resiliency on the managed endpoint; loading is subject to Outlook policy and performance decisions.

### Why Not VSTO?
Pure managed COM Add-ins (`IDTExtensibility2` + `IRibbonExtensibility`) registered in `HKCU\Software\Classes\CLSID` (both 64-bit and 32-bit registry views) eliminate:
- The external VSTO 2010 Runtime prerequisite.
- ClickOnce manifest signing / deployment trust prompts.
- Visual Studio Office Developer Tools build-machine dependencies.
- PIA version coupling (since interfaces are embedded directly and Office calls are late-bound).

## 3. What Users Need to Install

1. **Windows 10 (1903+) or Windows 11** (includes `.NET Framework 4.8` out of the box).
2. **Desktop Microsoft Office for Windows** (Microsoft 365, Office 2024, 2021, or 2019 — 64-bit or 32-bit; Classic Outlook for Outlook features).
3. Run **`OkelyOfficeSetup.exe`** (per-user install, no administrator elevation required).

## 4. Clean-room and deterministic build controls

- `Directory.Build.props` enables `<Deterministic>true</Deterministic>`, `<PathMap>` remapping workspace paths to `/okely-office/`, and strips debug symbols (`<DebugType>none</DebugType>`) in Release builds to avoid embedding workspace paths; the validator checks built artefacts.
- Isolated settings live strictly in `%LOCALAPPDATA%\OkelyOffice\settings.json` (overridable via `OKELY_OFFICE_DATA_DIR` for disposable test runs).
- `scripts\validate.ps1` scans source, build outputs, portable and embedded installer payloads, and metadata for prohibited patterns. It supports external private denylist/profile checks with redacted reports. Passing a pattern scan does not prove the absence of every possible proprietary value.
