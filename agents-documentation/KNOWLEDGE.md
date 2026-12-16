# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

General PowerShell and Pester pitfalls live in
`~/Git/Orchestrator/claude/knowledge/powershell-pitfalls.md`; this file keeps
only what's specific to this project.

## Environment and commands

- **Unit tests** (from the repo root, in a session that isn't elevated; run both):
  - `pwsh -NoProfile -File .\Tests\Invoke-UnitTests.ps1`
  - `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1` (from Git Bash: `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`)
  - The runner exits 0 only when every test passed. **Verified** 2026-12-16 (1.1.1, after Contesta's audit gaps), 94 tests, Pester 6.2.0: on PowerShell 7.6.11, 85 passed and 9 skipped (ImportExcel not installed), or 94 passed with ImportExcel 7.8.10 on PSModulePath (saved to a scratch folder, not installed); on Windows PowerShell 5.1.26100, 79 passed and 15 skipped, or 88 passed and 6 skipped with ImportExcel. The 6 are the `#Requires` tests, skipped because OZO 1.9.1 and OZOStrings 1.4.0 are installed in `C:\Program Files\WindowsPowerShell\Modules`, which a 5.1 child process always searches.
  - **Needs the development copies of OZO and OZOStrings** beside this repo (`..\OZO-PowerShell-Module`, `..\OZOStrings-PowerShell-Module`, on `development`) or in `$env:OZO_DEV_MODULE_ROOT`: `OZOTestSupport.ps1` copies `Get-OZOPropertyValue`, `Test-OZOProcessScript` and `ConvertTo-OZOExcelLiteral` from them, unchanged, into the fake OZO and OZOStrings modules, and throws if a copy is missing or older than the script's `#Requires`. `ExitCode.Tests.ps1` also runs the script with the real development OZO and OZOStrings (fakes for the rest), and checks that OZO 1.9.1, OZOStrings 1.4.0 or no OZOStrings stops it with exit 1 before it runs.
  - `ImportExcel.Tests.ps1` (PaulBlart's request) writes through the real `ConvertTo-OZOExcelLiteral` and real `Export-Excel`, then reads the cells back; skipped when ImportExcel isn't installed (it isn't on the workstation).
  - `-ScriptPath <copy>` runs only Script.Tests.ps1 and ExitCode.Tests.ps1 against another copy, e.g. 1.0.0 from `git show v1.0.0:ozo-ad-active-users-report.ps1` . Against 1.0.0: 20 passed, 23 failed on both editions. **Verified** 2026-12-13.
- **Lint:** `Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1` reports nothing (PSScriptAnalyzer 1.25.0). **Verified** 2026-12-13. PSScriptAnalyzer checks little inside classes, where most of the logic is.
- `Test-ScriptFileInfo` passes on 7 and 5.1 (a test checks it). **Verified**.
- The workstation now has RSAT ActiveDirectory 1.0.1.0, OZO 1.7.0/1.8.0/1.9.1, OZOAD 1.1.1, OZOLogger 1.2.1; not ImportExcel or OZOFiles. The tests don't depend on any of them: they load fakes and turn autoloading off. **Verified** 2026-12-13.

## Architecture and key facts

- One file, `ozo-ad-active-users-report.ps1`, version 1.1.1. Class `OZOADActiveUsers` runs everything from its constructor: validate (domain, then OutDir), get users, report (guarded by `ShouldProcess`), log. The script level wraps `::new()` in `Try`, exits 1 on failure, sets `$Host.SetShouldExit(1)` only when this script is the process's `-File` target, and rethrows an unexpected exception with `$PSCmdlet.ThrowTerminatingError`. **Verified** by tests.
- Dependencies: `#Requires -Modules ActiveDirectory,ImportExcel,OZO (>= 1.10.0),OZOAD,OZOLogger,OZOStrings (>= 1.5.0)`. Commands used: `Get-ADDomain`, `Export-Excel`, `Get-OZO8601Date -Time`, `Get-OZOPropertyValue`, `Test-OZOProcessScript` (OZO), `ConvertTo-OZOExcelLiteral` (OZOStrings), `Get-OZOADUsers -Enabled -UserProperties ...`, `New-OZOLogger` (its `.Write(message, level)` method). **Verified**.
- Dependency history: OZO 1.6.0 moved `Test-OZOPath` to OZOFiles; `New-OZOLogger` has always lived in OZOLogger (1.0.0 to 1.2.1 have `Write` and `SetConsoleOutput`, no `Log`). So 1.0.0 relied on undeclared modules. **Verified** from the module repos' tags.
- `Get-OZOADUsers`: OZOAD 1.0.0 writes all results as one object via `$PSCmdlet.WriteObject()` (an array, a single object, or `$null` when nothing matched); 1.1.0+ (alias of `Get-OZOADUser`) enumerates and filters `Enabled -eq $true` at the DC. The script unrolls with `ForEach-Object` and skips `$null`. Both are tested. **Verified** by reading both versions.
- Select-Object keeps the input's own property name (`-Property SAMACCOUNTNAME` on an object with `SamAccountName` gives `SamAccountName`), so column headers come from the AD objects. **Verified** on 7.
- Output file: `<OutDir full path>\<yyyyMMddHHmmss>-<domain Name>-OZO-AD-Active-Users-Report.xlsx`. OutDir is resolved with `$PSCmdlet.SessionState.Path.GetUnresolvedProviderPathFromPSPath` (literal, relative to the PowerShell location), must be a FileSystem folder, and is probed with `FileStream(CreateNew, DeleteOnClose)`. **Verified** by tests.
- The workbook holds personal data about every enabled user. **Verified**.
- ImportExcel 7.8.10 `Export-Excel` writes any string starting with `=` as a formula (no switch turns that off) and turns well-formed absolute URIs into links unless `-NoHyperLinkConversion` (`[String[]]`; `'*'` means every column) is given. **Verified** from the source on GitHub (`Public/Export-Excel.ps1` lines 82, 322-339); not installed here. Any other object is written as the text of its `ToString()`, with no formula, hyperlink or number conversion, so the script wraps text starting with `= + - @` in a `StringBuilder` (D10); **Verified** with real ImportExcel 7.8.10 on 5.1 and 7 in OZO-AD-Windows-Enumerate-Directory-Users. A leading apostrophe would show in the .xlsx cell. `-NoHyperLinkConversion` exists from ImportExcel 7.8.5, so the script passes it only when `Get-Command Export-Excel` lists it. The fake `Export-Excel` applies the same cell rules and records the .NET type of each value it receives (`InputTypes`), because for `+`, `-` and `@` text the cell alone can't show whether the script wrapped it (D10); `OldImportExcel` state fakes a version without the parameter.
- `[System.IO.FileInfo]::new($Path).Attributes` is -1 when nothing exists, and 1040 (Directory, ReparsePoint) for a broken junction, on 5.1 and 7. **Verified** 2026-12-13. The script uses it to refuse an existing report path (D11).

## Pitfalls and fixes

- In 1.0.0, `Select-Object` calculated properties that threw (`New-TimeSpan -Start $null`; `[DateTime]::FromFileTime([Int64]::MaxValue)`) left the cell empty but added an error record to `$Error` per user. 1.1.0 returns `$null` without throwing; even a caught exception inside the method lands in `$global:Error`, so the range is checked before `FromFileTime`. **Verified** on 5.1 and 7.
- `[List[PSCustomObject]]` class property set to `$null` (no users) then `.Count` throws under `Set-StrictMode -Version Latest`. 1.1.0 only ever `.Add()`s. **Verified**.
- The fake modules reproduce the ImportExcel exit-code quirk: with `$Host.SetShouldExit(1)` removed, the four "exits with 1" child tests fail on 5.1 and 7 (exit 0). So the guard is tested. **Verified** 2026-12-13 by mutant. Why these fakes trigger it (they call functions, `Get-Variable` and `ConvertFrom-Json` while loading) wasn't isolated.

## Known gaps

- `-Confirm` prompting isn't tested (no prompt host in the suite); `ShouldProcess` and `ConfirmImpact="Low"` are checked statically, and `-WhatIf` is tested.
- No live test against a real domain or real ImportExcel yet (plan section 4, `Lab` tag, not started).
