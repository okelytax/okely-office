# OKO Control Coverage Record

This matrix maps every section and control from the functional specifications (`01-Shared-Behaviour` through `06-Excel-Defined-Name-Catalogue`) to its supported host contexts, implementation status, and test coverage. Duplicate Ribbon placements share one command implementation and synchronized session state.

## 1. Shared Behaviour (All Four Hosts)

| Capability | Supported Contexts | Status | Test Coverage |
|---|---|---|---|
| Selection & invoking-window isolation | Excel, Word, PowerPoint, Classic Outlook | Implemented | Unit + Integration |
| Host Undo / UndoRecord grouping | Word (`UndoRecord`), PowerPoint (`StartNewUndoEntry`), Outlook (`WordEditor.Application.UndoRecord`); Excel warns + records backup sheet when Undo is cleared | Implemented | Integration |
| Profile colours (all 11 controls: `Text`, `Fill`, `Primary`, `Accent`, `Highlight`, `Dark accent`, `Light accent`, `Bright accent`, `Positive`, `Negative`, `Ink`) | Excel (Tab + Home), Word (Tab), PowerPoint (Tab + Home), Classic Outlook (Compose + Inline Reply) | Implemented | `ProfileAndColorTests` + Integration |
| Optional external neutral profile validation & graceful fallback | All hosts (`%LOCALAPPDATA%\OKO\profile.json`) | Implemented | `ProfileAndColorTests` |
| Configurable civil time (`YYYY-MM-DD`, `YYYY-MM-DDTHH:MM:SS±HH:MM`) & UTC (`YYYY-MM-DDTHH:MM:SSZ`) | Defaults to Windows system time zone (configurable in `OKOSetup.exe` with optional display label); `Date` & `Time` on all hosts; `UTC` / `Zulu` controls on Excel & Classic Outlook | Implemented | `TimeServiceTests` + `SafeRegressionTests` |
| Unicode clipboard copy with failure handling | All hosts (`ClipboardHelper`) | Implemented | Integration |
| `Build info` dialog | All hosts | Implemented | Unit + Integration |

## 2. Excel (`OKO.Excel`)

The compact Home groups place **OKO Formats** after Number (Thousands, Millions, Unscaled, Decimals, Negatives, Currency, Zeros, Alignment, More — with ISO Date in More and on the full tab), **Profile Colours** after Styles when a brand profile is active, and **OKO Tools** (Flags, Colour Scale, Clear All, Add Names, Finance Styles, Finance Silent, Prepare and Save, Gridlines, Inspect) at the right end of Home. They use the same callbacks and scope rules as the full tab. The full tab appends by default; existing ribbon customisations are preserved. Native Cell Styles orders the suite's 26 `__` financial formats before its 27 `_` model styles, with WCAG 2.1 AA contrast enforcement (≥ 4.5:1 text / ≥ 3.0:1 borders). Installing model styles also overwrites Excel's 15 overlapping built-in model styles in place (saving a restore backup) and migrates/removes legacy `A_*` model styles on unprotected workbooks. See [Home shortcuts and style ordering](../README.md#excel-home-shortcuts-and-style-ordering).

| Section | Controls / Options | Supported Contexts | Status | Test Coverage |
|---|---|---|---|---|
| Number formats & Scope | `Scope` (`Selection`, `Table Column`, `Pivot Value Field` — synced dropdown + More menu), `Thousands`, `Millions`, `Billions`, `Trillions`, `Unscaled`, `Decimals`, `Date` (full tab + Home More), `Negatives`, `Currency`, `Zeros` (`0`, `Dash`, `Nil`, `Blank`, read-only `Mixed`) | `OKO` tab + `Home` tab (`OKO Formats`); active workbook & scope | Implemented | `ExcelCoreTests` + `ExcelIntegrationTests` |
| More & Explicit formats | `Suffix case (m / M)`, `Suffix spacing (m / ' m')`, `Debit / Credit labels`, `Movement arrows`, `Basis points…` (`Rate -> bps` / `bps -> Rate` with `OKO_Bps_Recovery` / `Display suffix only` / `Cancel`), `Centre Across` (full-tab `More`), `Finance Default`, `General`, `Number 0/2 dp`, `Currency 0/2 dp`, `Percent 0/2 dp`, `ISO Date (yyyy-mm-dd)` (`Home > More`, plus direct `Date` on full tab), `Convert amounts to text…` (with preview + `OKO_Convert_Backup`), `Replace matching formats`, `All sheets` | `More` menu on `OKO` & `Home` tabs | Implemented | `ExcelCoreTests` + `TableCleanupAndCurrencyTests` + `ExcelIntegrationTests` |
| Model Styles | Full-height native `CellStylesGallery`, `Finance Formats` menu (`Finance Silent (Ctrl+1)`, `Finance Styles (__*)`, first-click default reset), `Insert model styles` (interactive live-swatch colour-source dialog: overwrite `Page Layout > Colors` with OKO profile colours, adopt the workbook's existing theme colours for structural roles while preserving semantic Good/Bad/Neutral/Input/Links, or apply OKO colours to styles only; overwrites Excel's 15 overlapping built-in model styles with automatic Custom XML style+theme restore backup, installs all 27 `_` styles with WCAG-readable colours and `IncludeNumber=false`/`IncludeAlignment=false`/`IncludeProtection=false`, and migrates/deletes legacy `A_*` styles), `Style Options` (`Reset Cells to Workbook Normal`, `Reset Cells to Blank Excel Default`, `Apply Brand to Built-in Styles` with verified pre-change Custom XML backup & refreshable re-apply, `Restore Built-in Excel Styles`), plus always-visible `Headings` (`Title`, `H1`–`H4`, `Table`) and expanded `Model Roles` (`Input`/`Output`/`Calculation`, `Same-sheet`/`Other-sheet`/`External-workbook` links, `Check Cell`/`Note`/`Explanatory Text`, `Normal`/`Total`/`Other roles`, `Good`/`Neutral`/`Bad`) groups | `OKO` tab; workbook-local | Implemented | `ExcelCoreTests` + `ProfileAndColorTests` + `ExcelIntegrationTests` |
| Alignment | `Centre Across` (no merge), `Top Left`, `Centre`, `Top Right` (3-step vertical cycles), `1st L / Rest R`, `1st L / Rest R / Last L` (2×3 grid; preserves cells' native `WrapText`) | `OKO` tab + `Home` tab (`OKO Formats > Alignment` menu); always actual selection | Implemented | `GeometryAndAlignmentTests` + `ExcelIntegrationTests` |
| Profile Colours | All 11 controls | `OKO` tab + `Home` tab (after `Styles`) | Implemented | `ProfileAndColorTests` |
| Conditional Formats | `Flags` (5-step numeric sign cycle: `+Green/-Red` → `+Green/-Green` → `+Red/-Red` → `+Red/-Green` → `Off`, flagging all `> 0` and `< 0` values while leaving `0` and blanks unflagged), `Colour Scale` (matching 5-step sign-anchored 3-colour fill cycle with WCAG-readable dark-text fills, white `0`/blank cells, and companion text-movement rules), `Clear All` (direct `FormatConditions.Delete()` per selected area) | `OKO` tab + `Home` (`OKO Tools`) | Implemented | `ExcelCoreTests` + `ExcelIntegrationTests` |
| Tools & Right-Click | `Inspect`, `Prepare and Save`, `Zulu (UTC)`, `Gridlines`, `Breaks`, `Date`, `Time`, `Workbook palette`, `Copy sheet and cell reference`, `Copy sheet and cell reference & link` (snapshots `'Sheet'!Range` into `Win+V` clipboard history, then invokes native OneDrive/SharePoint `CopyLinkToRange` or copies a local `file:///...#SubAddress` URL), `Copy formula reference` (`Advanced` menu), `Build info` | `OKO` tab (3×3 `Tools` grid), `Advanced` menu, plus all 9 native RibbonX `<contextMenus>` (`Cell`, `CellLayout`, `Row`, `RowLayout`, `Column`, `ColumnLayout`, `ListRange`, `ListRangeLayout`, `PivotTable`) | Implemented | `ExcelCoreTests` + `ExcelIntegrationTests` |
| Lambda Library (29) | `Add Names` (29 public names: 5 constants + 24 `LAMBDA` functions with dependency lock & rollback), `Show Names`, `Remove Names`, `Remove "OKO"` (collision-blocked + rollback), `Embed Names` (preview + `OKO_Embedded_Backup`) *(Australian Tax Review has been split into the standalone `okely-tax-review` companion project)* | `OKO` tab; workbook-local (Microsoft 365 Excel) | Implemented | `ExcelCoreTests` + live Excel formula calculation in `ExcelIntegrationTests` |

## 3. Word (`OKO.Word` — Application-Level COM Add-in, No `.dotm`)

| Section | Controls / Options | Supported Contexts | Status | Test Coverage |
|---|---|---|---|---|
| Paragraph | `Spacing 0`, `Indent 0` | Active document selection & selected text boxes | Implemented | `WordIntegrationTests` |
| Margins | `All 0`, `All 0.01`, `Set`, `Top +0.01`, `Bottom +0.01`, `L/R +0.01` | Selected table cells, whole table, or text boxes | Implemented | `GeometryAndAlignmentTests` + `WordIntegrationTests` |
| Bullets | `Reset 0/0.1`, `M>B +0.1`, `M>B -0.1`, `B>T +0.1`, `B>T -0.1`, `Profile default` (hidden until valid brand profile), `Off` (retains indents) | Active paragraphs / text boxes | Implemented | `GeometryAndAlignmentTests` + `WordIntegrationTests` |
| Alignment | `Top Left`, `Centre`, `Top Right` (all 3 cycle T→M→B starting at Top) | Paragraphs, table cells, text boxes | Implemented | `GeometryAndAlignmentTests` + `WordIntegrationTests` |
| Profile Colours | All 11 controls | Selected text, table cells, text boxes | Implemented | `ProfileAndColorTests` |
| Tools | `Convert` (splits around Word `Fields`, previews converted/skipped, single `UndoRecord`), `Date`, `Time`, `Clean Table` (whole table reaches final cell; cell selection preserves others; idempotent), `Copy Table`, `Paste Table`, `Pane`, `Inspect`, `Build info` | Active Word document | Implemented | `TableCleanupAndCurrencyTests` + `WordIntegrationTests` |

## 4. PowerPoint (`OKO.PowerPoint`)

| Section | Controls / Options | Supported Contexts | Status | Test Coverage |
|---|---|---|---|---|
| Margins | `All 0`, `All 0.01`, `Set`, `Top +0.01`, `Bottom +0.01`, `L/R +0.01` (text insets/cell padding only; never resizes shapes) | Text selection, text boxes, selected cells, whole tables, confirmed slide-thumbnail bulk selection | Implemented | `GeometryAndAlignmentTests` + `PowerPointIntegrationTests` |
| Bullets | `Reset 0/0.10`, `Bullet +0.10`, `Bullet -0.10`, `Gap +0.10`, `Gap -0.10`, `Off` (retains indents) | Paragraphs in text boxes / table cells | Implemented | `GeometryAndAlignmentTests` + `PowerPointIntegrationTests` |
| Paragraph & Alignment | `Spacing 0`, `Top Left` (T→M→B cycle), `Centre` (M→B→T cycle), `Top Right` (T→M→B cycle) | Text boxes, cells, whole tables | Implemented | `GeometryAndAlignmentTests` + `PowerPointIntegrationTests` |
| Profile Colours | All 11 controls | `OKO` tab + `TabHome` (`Profile Colours` / active profile label) | Implemented | `ProfileAndColorTests` + `PowerPointIntegrationTests` |
| Tools | `Date`, `Time`, `Clean Table` (explicit 1..Rows × 1..Cols iteration guarantees last cell is cleaned; single-cell preserves siblings; neighbouring tables untouched; idempotent), `Copy Table`, `Paste Table` (selected shapes or tables; reports unsupported attributes), `Pane`, `Inspect`, `Build info` | Active slide selection | Implemented | `TableCleanupAndCurrencyTests` + `PowerPointIntegrationTests` |

## 5. Classic Outlook (`OKO.Outlook`)

| Section | Controls / Options | Supported Contexts | Status | Test Coverage |
|---|---|---|---|---|
| Context Isolation | Separate Ribbons for `Mail.Compose`, `Explorer` (Mail + Inline Reply + `TabCalendar`), `Mail.Read` (no editing controls), `Appointment` / Meeting windows; strict `control.Context` isolation | Classic Outlook desktop windows | Implemented | `OutlookIntegrationTests` (all 4 Ribbon XMLs validated) |
| Draft Formatting | `Paste & Format` (blank line required, rich or plain clipboard, destination font, single `UndoRecord`), `Format Selection` (selection or caret-in-table; single spacing, 0 pt before/after, single blank paragraph between body blocks & tables, preserves numbered lists/sign-off+name/hyperlinks/emphasis/unselected signature; dark header + 0.5 pt internal rules + open outer edges + smart numeric column alignment; idempotent) | Editable HTML/RTF drafts in `Mail.Compose` and `Explorer` inline replies (plain-text & sent items refused) | Implemented | `OutlookCoreTests` + live `WordEditor` verification in `OutlookIntegrationTests` |
| Native Font (15) & Native Paragraph (15 + 2) | Native `idMso` Font, FontSize, Increase/Decrease, ChangeCase, ClearFormatting, Bold, Italic, Underline, Strikethrough, Sub/Superscript, Highlight, FontColor, FontDialog, Bullets/Numbering/Multilevel galleries, Indents, Sort, ParagraphMarks, Align L/C/R/J, LineSpacing, Shading, Borders, ParagraphDialog, plus `Spacing 0`, `Indent 0` | `Mail.Compose` (`Explorer` exposes inline `Spacing 0`/`Indent 0`) | Implemented | Ribbon XML validated; live UI check requires disposable Outlook profile |
| Margins & Table Layout | `All 0`, `All 0.01`, `Set`, `Top +0.01`, `Bottom +0.01`, `L/R +0.01`, `Fixed layout` (`AllowAutoFit = false`), `Cell indents 0` | `Mail.Compose` & `Explorer` inline replies | Implemented | `GeometryAndAlignmentTests` + live profile checklist |
| Bullets & Positioning | `Reset 0/0.1`, `M>B ±0.1`, `B>T ±0.1`, `Profile default`, `Off`, plus fixed non-cycling `Top Left`, `Centre`, `Top Right` | `Mail.Compose` (`Explorer` exposes positioning) | Implemented | `GeometryAndAlignmentTests` |
| Profile Colours | All 11 controls | `Mail.Compose` & `Explorer` inline replies | Implemented | `ProfileAndColorTests` |
| Table & Inspection Tools | `Clean Table`, `Copy Table`, `Paste Table` (`Mail.Compose` & `Explorer` inline replies), `Inspect` (`Mail.Compose`) | `Mail.Compose` & `Explorer` inline replies | Implemented | `TableCleanupAndCurrencyTests` |
| Approval & Prompts | Dedicated `Approval` / `OKO Approval` group in `Mail.Read` and `Explorer` (`Approval`: separate unsent draft with blank To/Cc and mandatory non-send Bcc placeholder, intended recipients in body with current Outlook user automatically removed from proposed Cc and deduplicated, regular + inline CID attachments copied, original draft untouched; omitted from `Mail.Compose` drafting ribbon), plus separate `Prompts` / `OKO Prompts` group (`Respond`, `Review draft`, `Change draft`: one Unicode `.msg` with editable `.txt`/`.md` task brief + embedded attachments) and `Load Prompts` dialog (on `OKO` tabs in Explorer, Reading, and Drafting plus Drafting's `Message` tab; omitted from Explorer Home tab; falls back to built-in defaults when no custom file is loaded) | `Mail.Compose` (`Prompts` + `Load Prompts`), `Mail.Read` (`Approval`, `Respond`, `Load Prompts` on `OKO` tab), `Explorer` (`Approval`, `Prompts`, `Load Prompts` on `OKO` tab) | Implemented | `OutlookCoreTests` + `SafeRegressionTests` + live profile checklist |
| Save Email | Compact 3-row stack: `Save Email` (single or multi-select Unicode `.msg`), `Subject` (filename-only subject prompt; cancel leaves original untouched), `Save Folder` (session-only; defaults to OS redirected Downloads; resets on next Outlook session) | `Mail.Compose`, `Mail.Read`, `Explorer` (both built-in and `OKO` tabs) | Implemented | `OutlookCoreTests` (`ExportNamingService`) + `SafeRegressionTests` + live profile checklist |
| Copy Details | `Email time / Meeting time` (store-aware Sent vs Received; dual configured local zone + GMT; excludes unsent & recurring series master; all-day calendar date with no invented clock/GMT), `Sender/Organiser + day` (actual Sent time for mail; configured local zone period + optional GMT), `Sender/Organiser + time`; preserves clipboard on error | `Mail.Read`, `Explorer` (Mail + `TabCalendar`), `Appointment` | Implemented | `OutlookCoreTests` (`ItemTimeFormatter` including DST & midnight crossing) |
| Current Time & About | `Date` (configured local zone), `Time` (configured local zone or UTC per Zulu), `UTC (fixed)`, `Zulu time (UTC)` (persisted and synchronized across Mail, Calendar, Appointment placements), `Build info` | All Classic Outlook Ribbons | Implemented | `TimeServiceTests` |

## 6. Known Host / Environment Notes

- **Test isolation:** Default integration tests use safe package/adapter fixtures. `-DirectOffice` uses unregistered objects and disposable Office documents, including standalone Word for Outlook formatting. `-LiveOffice` requires a separate disposable Windows account/VM with no installed suite, all Office hosts closed, and an offline Outlook profile. A different MAPI profile alone does not isolate HKCU. See [testing modes](TESTING.md).
- **Excel native Undo after COM cell mutations:** Excel clears its native Undo stack when COM add-ins modify cell values/formulas (`Convert amounts to text…`, `Basis points…` rate conversion, `Embed Names`). OKO explicitly warns prior to mutation and writes recoverable backup records (`OKO_Convert_Backup`, `OKO_Bps_Recovery`, `OKO_Embedded_Backup`) in the active workbook.

## Approved regression fixes

| Delta | Automated checks |
|---|---|
| D1 | Safe default integration mode, selected-host process guard, blocked live-install prerequisites |
| D2 | Failed name replacement included in verified rollback |
| D3 | All 29 entries evaluated in Excel, omitted optional arguments, supplied forecast timelines, rolling windows, and materiality/error options |
| D4 | Exact coloured DR/CR, arrows, and bidirectional bps strings preserve zero/text sections |
| D5 | Backup write failure prevents style writes; reset failure retains recovery; underline changes hash; Title/Heading 1 solid fill (`IncludePatterns`); native fresh-default reset; all 27 model fonts and four cell borders |
| D6 | Calculated Show Names values; quoted sheet names remain intact during embedding |
| D7 | Supported Flat OPC style/dependency XML; injected partial transfer restores XML and all four paddings |
| D8 | Header-story Convert protects fields; cleanup range stays in the cell's story |
| D9 | Changing horizontal alignment restarts Word's vertical cycle at Top |
| D10 | PowerPoint legacy bullet sync addresses the selected character range |
| D11 | INI/JSON approval Bcc overrides, blank-value fallback, and controller use |
| D12 | Pop-out failure prevents saving/export; Explorer resolution covers single, batch, moved, and missing-folder cases |
| D13 | Redacted external denylist detection in source, portable and embedded binaries; neutral package and missing-manifest controls |

These checks are code/API evidence. Native startup, endpoint controls, managed document saving, interactive conflict approval, Exchange/shared stores, and live inline export remain subject to the [cutover acceptance checks](WINDOWS-CUTOVER.md).
