# Testing and verification

Build and run tests from local storage, with TEMP/TMP and SDK caches outside synced folders. See [Windows cutover and rollback](WINDOWS-CUTOVER.md) for the complete pre-flight and deployment procedure.

```powershell
.\scripts\build.ps1
.\scripts\test.ps1 -Integration
.\scripts\validate.ps1
.\dist\OkelyOfficeSetup.exe --validate
```

The build accepts `-DotNetPath` for a locally installed SDK. Output still targets .NET Framework 4.8, AnyCPU. Release builds remap compilation paths and omit PDBs. Review the validator result rather than assuming compilation proves clean-room compliance.

## Safe tests in the working Windows account

`test.ps1` runs pure unit tests. `test.ps1 -Integration` also extracts a temporary installer payload, loads unregistered adapter objects, and injects failures. It does not install/uninstall, alter Office registrations, start Office, or open a mailbox. Validator regressions use copied packages in local temporary directories and synthetic prohibited values to verify detection and redaction in source, portable archives, and the installer's embedded payload.

Coverage includes attempted-name replacement rollback, forecast timelines and option validation, coloured number formats, Quick Style recovery persistence/reset failure/underline signatures, calculated defined-name values, quoted-sheet embedding, Word style XML/dependencies and partial-transfer rollback, story-safe cleanup/conversion, alignment, PowerPoint selected-paragraph offsets, configured approval guards, and inline-save failure before export.

## Disposable documents through unregistered adapters

```powershell
# Close selected target hosts first; never force-close user documents.
.\scripts\test.ps1 -Integration -DirectOffice
# Or limit native automation, for example:
.\scripts\test.ps1 -Integration -DirectOffice -Hosts excel
```

This mode creates disposable Excel, Word, and PowerPoint instances and attaches new add-in objects in memory. It exercises real Office APIs without registering the new suite. Outlook draft formatting runs against a disposable standalone Word document; Outlook and the active mailbox are not opened. Outlook being open does not block this WordEditor-only test, but Word must be closed. The runner refuses to start a selected host that is already running.

Excel tests cover all 29 picker entries, genuine omitted optional arguments, six-argument forecasts against supplied timelines, rolling functions, the separate 63-row Tax Review table, formats, styles, names, and native conditional formats. Desktop API tests do not establish native COM startup loading, deployment policy compatibility, or Exchange behaviour.

## Installation tests in a separate Windows account or VM

```powershell
.\scripts\test.ps1 -Integration -LiveOffice -OutlookProfile 'OkelyDisposableTest'
```

This mode installs and uninstalls real HKCU registrations. Use only a separate disposable Windows account/VM without an existing suite, with all Office hosts closed. A different Outlook profile in the working Windows account does not isolate HKCU. The runner blocks existing suite registrations or legacy templates. Settings are redirected, and unrelated Office add-in registrations are compared before/after.

Provide an offline disposable MAPI profile with no live transport for Outlook operations. Approval must create a separate unsent draft and always include `donotsend` or its configured non-empty override in Bcc. Never send or queue test mail in the work mailbox.

## Clean-room audit and remaining live acceptance

`validate.ps1` scans source, build outputs, portable archives, embedded installer payloads, manifests, and packaged prompts. It checks path/identity/secret patterns and derives additional prohibited colours and labels from the external user profile. Add private names, domains, or tenant values using `-DenyListPath` pointing to an external JSON file containing `{"terms":["private value"]}`. Matching private values are redacted in reports. `-SourceOnly` permits an audit without a release package. Pattern scanning is evidence, not a guarantee that arbitrary proprietary material is absent.

Native startup/loading for all four unsigned DLLs, 32-bit Office, Outlook Resiliency/startup timing, WDAC/AppLocker/Intune, managed Word labels, shared Exchange stores, event invalidation, submitted-message blocking, inline pop-out/export attachment fidelity, and interactive style-conflict handling need the cutover runbook's acceptance checks. Report passed tests separately from unverified cases.

## Accepted live cutover: 3 December 2026

The user accepted the installed build from `09f0ef2dedc4844ae1c68a3bc357a9e3cc92c8c0` with the Outlook save-first limitation below. No executable code was changed as part of recording that acceptance.

All four registered add-ins connected on startup on the tested x64 desktop Office installation. Each displayed one Okely Office Ribbon with the external profile controls visible. Disposable checks passed for Excel numeric formatting with formula/value preservation, Word paragraph spacing with text preservation, and PowerPoint text margins with text preservation. Classic Outlook's legacy add-in was disconnected; saved-draft paragraph formatting and table header styling passed with no recipients and `Submitted=False`. Outlook Event ID 45 recorded the new per-user add-in with Load Behavior 3 and a boot time of 189 ms. No matching enforced Code Integrity or AppLocker block was found during these checks; this does not establish the full effective Intune policy or compatibility on other endpoints.

**Known limitation:** a new unsaved Outlook item reported its parent as Outbox before it had an EntryID. Formatting was blocked by the existing guard. After the same item saved to Drafts, formatting worked. The accepted workaround is to save new drafts first; the underlying issue remains deferred. No email was sent by the tests, and no Office process was force-closed. The original profile and prompt files were preserved, with verified backups retained outside the repository.

These were startup and basic smoke checks. They do not establish 32-bit compatibility, managed Word style-transfer acceptance, live inline export or Approval fidelity, shared-store behaviour, or transport-specific submitted-message handling. See the [cutover runbook](WINDOWS-CUTOVER.md) for the remaining acceptance checks and rollback procedure.
