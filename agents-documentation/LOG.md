# Session log

Newest first. Use 3–6 lines per session.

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
