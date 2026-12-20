# Session log

## 2026-12-19 (README credit: Claude only)

Agents: the consultant, Commela (README edit), Lawra (wording review).
- Acknowledgements in the root README now credits Claude (Anthropic) and Claude Code only,
  not individual agents (the human's decision; wording rules in Orchestrator
  `claude/agents/commela.md`). Contributors below stays the internal record.
- Documentation only; no tests run. Before a release, check the credit's versions
  ("Version N was" versus "and later") still match.

## 2026-12-18 (release v1.1.1, consolidation Phase 4)

- Agents: consultant (merge-release; the human approved the draft).
- Squash-merged `development` into `main` (PR #3, merge `6225db9`); release v1.1.1: https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/releases/tag/v1.1.1. `development` rebuilt from `main`.
- Next: the human publishes with OZO-Publish-PowerShell 2.0.2; the consultant verifies.

Newest first. Use 3–6 lines per session.

## 2026-12-17 (Contesta: pre-publication re-run at `f985bc5`; green)

- Agents: Contesta. Code and tests not edited. Sibling dev modules: OZO-PowerShell-Module `ae7fc37`, OZOStrings-PowerShell-Module `ae1c814` (D12 guard), both `development`.
- Official run, unelevated, the documented commands from the repo root, with ImportExcel 7.8.10 (saved, not installed, in `%LOCALAPPDATA%\Temp\ozo-importexcel-scratch`) added to `PSModulePath`: **94 passed on Windows PowerShell 5.1.26100.10248 and PowerShell 7.6.11** (Pester 6.2.0, Windows 11 10.0.26300), exit 0, none skipped. All 9 real-ImportExcel tests ran.
- Refusal: with only OZO 1.9.1 and OZOStrings 1.4.0 installed, the `#Requires` exit-code tests (`Tests/Unit/ExitCode.Tests.ps1:128`, `:145`) ran (none skipped) and passed.

## 2026-12-16 AD lab run, consolidation Phase 3 (Linny)

- Script 1.1.1 at `d3da078`, run on the AD lab **DC** (Windows Server 2025, WinPS 5.1.26100.1591; the client was busy) with ImportExcel 7.8.10, OZOAD 1.1.1, OZOLogger 1.2.1 and the dev OZO 1.10.0 (`4a3d60d`) and OZOStrings 1.5.0 (`2159252`) installed for all users. Test users in a temporary OU, deleted afterwards. **All checks pass.**
- Guard (`ConvertTo-OZOExcelLiteral`), read back with `[OfficeOpenXml.ExcelPackage]`: Surname `=1+1`/`@At`, GivenName `+SUM(1,2)`/`-Minus`, Title `-2+3`/`https://example.invalid/title`, Office `@SUM(A1)`/`+44 20 7946 0000`, Department `https://example.invalid/x`/`-5` are String cells with the literal text, empty `.Formula`, no `.Hyperlink`. Ordinary values unchanged: the 22 lab users' text, DateTime and Double cells as before.
- Exit codes (`-File`): success 0; `-WhatIf` 0, no file; missing OutDir 1; existing report path 1 (41 canary files untouched). Log: `Process starting`, `Export Complete. Please see ...`, `Process complete`; errors logged on the failures.

## 2026-12-16 Version-aware 5.1 skip for the exit-code tests (tests only)

- Agents: Pshelly (briefed by the consultant).
- The `-File` exit-code tests now skip only for an installed OZO or OZOStrings that meets the `#Requires` minimum, using `Get-OZORequiredVersion`, `Get-OZOChildModulePath` and `Get-OZOQualifyingModule` as in OZO-AD-Manage-Directory-Objects (it throws if no minimum is read). Older installed copies no longer skip them, so they run on 5.1 here.
- Tests: 94 passed with ImportExcel 7.8.10, 85 passed and 9 skipped without, on 7.6.11 and 5.1. PSScriptAnalyzer clean.

## 2026-12-16 Function consolidation, Phase 2 (1.1.1)

- Agents: Pshelly (briefed by the consultant)
- Replaced `GetPropertyValue`, `GetLiteralText` and the inline `-File` test with OZO 1.10.0 `Get-OZOPropertyValue`, `Test-OZOProcessScript` and OZOStrings 1.5.0 `ConvertTo-OZOExcelLiteral`; `#Requires` OZO 1.10.0 and OZOStrings 1.5.0 (new). Cells starting with tab or CR are now wrapped too (CHANGELOG).
- Tests: dev-module functions copied into the fakes; `#Requires` version tests; real-module run; PaulBlart's real ImportExcel test. 83 passed, 7 skipped on 7.6.11 and 5.1; 90 passed with ImportExcel 7.8.10. PSScriptAnalyzer clean.

## 2026-12-13 Gallery publish verified

- Agents: consultant
- The human signed and published 1.1.0; the consultant checked the Gallery nupkg (ID, version, Valid signature with thumbprint 19427FB7...529D, timestamped) against `git archive` of v1.1.0: match. AD lab VMs shut down.

## 2026-12-13 Release v1.1.0 (merge-release)

- Agents: consultant
- PR #2 squash-merged to main (046a9f5); release v1.1.0: https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/releases/tag/v1.1.0. development rebuilt from main.
- Next: the human signs and publishes 1.1.0 to the PowerShell Gallery; then the consultant verifies it.

## 2026-12-13 Third pass: the human's review (handoff)

- Agents: consultant
- The human approved D2-D11 and start year 2025 (D13); who runs the report is the using organisation's policy; proposals not taken up. No code change.
- Next: merge-release (the human asked for it after this handoff); the human signs and publishes 1.1.0.

## 2026-12-13 Second pass (handoff)

- Agents: consultant, Linny, Contesta, Pshelly, Commela
- AD lab run passed (Linny); Contesta audit green but hollow (M03, M04, M14, M15 survived), Pshelly added tests (73), re-audit green and sound, all four killed; Commela README note and credits.
- Consultant reverted Pshelly's help spelling change (`SAMAccountName`): header keeps the object's own name.
- Next: the human reviews D2-D11 and the proposals; merge-release.


## 2026-12-13 Docs: ImportExcel bracket note and credits (Commela)

- Docs only. README Notes: ImportExcel 7.8.10 can't read back a report in a folder with `[` or `]` (from Linny's lab run). Credits: Linny added to README Acknowledgements and Contributors; Contesta's entry confirmed (audit done); Pshelly's entry notes the missing tests. `SamAccountName` left as is. README test commands match KNOWLEDGE (README gives no count). Nothing committed.

## 2026-12-13 Contesta re-audit

- Official run (`2ad9dac` + uncommitted tests): 73/73, exit 0, on 5.1.26100.9818 and 7.6.11 (Pester 6.2.0), unelevated. Re-ran M03, M04, M14 (re-created as `[Math]::Max(0, days)`) and M15 on temp copies: all killed on both editions. Verdict: green and sound. `TestPathInUse` catch accepted untested (fails safe; not reached on 5.1 with a long path). Nothing committed.

## 2026-12-13 Missing tests from Contesta's audit (Pshelly)

- Tests only, no logic change. Fake `Export-Excel` records each value's .NET type (`InputTypes`). New/changed in `Script.Tests.ps1`: `+5` row and a received-type check in the formula test (renamed; kills M03, M04); number-like Office `12345` stays a `[Double]` (M15); `-PwdDaysAgo -3` gives `[Int]` -2 (M14). `ExitCode.Tests.ps1`: existing report file with `-File` exits 1, file unchanged, no `Export-Excel` call (fails on M09, M11). D10 note for the human.
- 73/73, exit 0, on pwsh 7.6.11 and WinPS 5.1, unelevated; each new test fails on its mutant on both editions. PSScriptAnalyzer 1.25.0: 0 findings. `TestPathInUse` catch left untested (not reachable through the script without faking an invalid domain name; on 7 an invalid name gives attributes 0, not an exception).
- Script help: column spelled `SAMAccountName` (reverted by the consultant: `Select-Object`/AD property bags keep the object's own name, `SamAccountName`, whatever case was requested, so help and README were already right; unverified in a real workbook). KNOWLEDGE test count 66 -> 73. Nothing committed.

## 2026-12-13 Contesta audit

- Official run at `2ad9dac`: 69/69, exit 0, on 5.1.26100.9818 and 7.6.11 (Pester 6.2.0). Verdict: green but hollow (narrow). Mutants M01-M17: 13 killed, 4 survived (M03, M04, M14, M15; see STATUS.md). Missing tests go to Pshelly. Nothing committed.

## 2026-12-13 AD lab run (Linny)

- Script at `2ad9dac` (development), run on the AD lab client (Windows 11, WinPS 5.1.26100.1591 and pwsh 7.6.11, RSAT AD 1.0.1.0, ImportExcel 7.8.10, OZO 1.9.1, OZOAD 1.1.1, OZOLogger 1.2.1) against `contoso.com`. Test users in a temporary OU, deleted afterwards. **All checks pass** on 5.1 and 7.
- Formula text: Surname `=1+1`/`@At`, GivenName `+SUM(1,2)`/`-Minus`, Title `-2+3`, Office `@SUM(A1)`/`+44 20 7946 0000`, Department `=HYPERLINK(...)`/`-5` all stored as String cells with unchanged text; 0 formula cells, 0 hyperlinks (Title `https://example.invalid/x` stays text). Description and displayName aren't report columns, so they were set but not reported.
- `-NoHyperLinkConversion '*'` binds with ImportExcel 7.8.10 on 5.1 and 7 (control: without it the same URL becomes a hyperlink).
- OutDir `C:\Work\...\Out [x]`: report written, exit 0 (both editions). Reading it back with `Open-ExcelPackage -Path`/`Import-Excel -Path` fails ("Could not find ..."/"file not found"): ImportExcel 7.8.10 uses `Test-Path -Path` (wildcards). Not the script's problem.
- Exit codes, `-File`: success 0/0; missing OutDir 1/1; existing report file 1/1 (canary files untouched).

## 2026-12-13 (handoff)

- Agents: consultant, Pshelly, PaulBlart, Lawra, Commela
- PaulBlart's review: F1 medium (formula/hyperlink injection) fixed with StringBuilder wrapping and conditional `-NoHyperLinkConversion`; F2 low fixed (existing report file, exit 1, D11); F3 docs done; F7 canaries added. 69 tests pass on 5.1 and 7.
- Lawra: standard licence wording, start year 2025, License/Trademarks/Personal data. Commela: docs pass (M3). The human approved the onboarding plan (D12).
- Next: Contesta audit and official run; AD lab run with real ImportExcel 7.8.x (ask orchestrator-77 first); the human reviews D2-D11, start year, report audience.
## 2026-12-13 (F1 revised)

- Agents: Pshelly (briefed by the consultant)
- F1: `GetLiteralText` now wraps `= + - @` text in a `StringBuilder` (plain text cell, unchanged text) instead of prefixing an apostrophe, which shows in .xlsx cells; `-NoHyperLinkConversion '*'` only when `Export-Excel` has it (ImportExcel 7.8.5+). Same as OZO-AD-Windows-Enumerate-Directory-Users D5.
- Fake `Export-Excel` records cells by ImportExcel 7.8.10 rules and writes them to the stand-in file as JSON; `OldImportExcel` state fakes a pre-7.8.5 version. New tests: `-5` stays text, fake self-check, old-ImportExcel `-File` run; `Get-Command` added to the allowed built-ins.
- 69/69 on pwsh and 5.1; PSScriptAnalyzer clean. Docs (README, CHANGELOG, D10, KNOWLEDGE) updated. Nothing committed.

## 2026-12-13 (security fixes)

- Agents: Pshelly (briefed by the consultant)
- PaulBlart's F1: text cells starting with `=`, `+`, `-` or `@` get an apostrophe; `Export-Excel -NoHyperLinkConversion '*'` (parameter checked in ImportExcel 7.8.10 source). F2: refuse (error, exit 1) when anything exists at the report path, broken junctions included. F7: canaries in three `-File` tests; the fake `New-OZOLogger` now records its call.
- 66/66 on 7.6.11 and 5.1; the 8 new tests fail with the fixes removed. PSScriptAnalyzer clean. D10, D11 for the human to review. Nothing committed.

## 2026-12-13

- Agents: Pshelly (briefed by the consultant)
- M2: reviewed and fixed the script, now 1.1.0: exit codes (with the ImportExcel `SetShouldExit` guard), `Validates` comparison, second `Get-ADDomain`, `.Log()` call, unguarded `Export-Excel`, undeclared OZOLogger and OZOFiles dependencies, `-WhatIf`, hidden error records for never-set/never-expiring passwords, strict mode, help, PSScriptInfo.
- M4: Pester suite (fake modules, real file, in-process and `-File`): 57/57 on 7.6.11 and 5.1; 23 fail on 1.0.0. PSScriptAnalyzer clean. SECURITY.md, CHANGELOG, README test section.
- Decisions D2-D9 recorded for the human to review. Nothing committed. Next: Contesta audit, Commela (M3), Lawra, PaulBlart.

## 2026-12-04

- Agents: consultant, Pshelly
- Onboarding: Pshelly read the README, CHANGELOG and script, ran PSScriptAnalyzer (6 Information findings, all trailing whitespace) and the parser (clean), and checked which modules are installed locally.
- Created `agents-documentation/` and the onboarding plan; added the agent-documentation pointer to the repo-root `CLAUDE.md`.
- No code or project docs changed. Main findings: no test suite (critical), a comparison used as an assignment, a possibly missing logger method, and personal data in the output.
