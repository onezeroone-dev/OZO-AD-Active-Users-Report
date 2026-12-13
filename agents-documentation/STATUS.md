# Status: resume here

Last handoff: 2026-12-13 (consultant, with Pshelly, PaulBlart, Lawra and Commela)

Version 1.1.0 is on `development`, brought to the house standard on 2026-12-13 while the human slept; the human approved the onboarding plan the same day (DECISIONS D12). Not released or published. Open questions were decided on the human's behalf in [DECISIONS.md](DECISIONS.md) D2-D11, each marked **For the human to review**.

## Done

- Script reviewed and fixed by Pshelly (see [LOG.md](LOG.md) and CHANGELOG.md 1.1.0): exit codes, the three crash bugs from the onboarding plan, undeclared dependencies, `-WhatIf`, error records for never-set and never-expiring passwords, strict mode, help.
- Pester suite in `Tests/`: 69 tests, all passing on PowerShell 7.6.11 and Windows PowerShell 5.1 (Pshelly's run, 2026-12-13); PSScriptAnalyzer clean with `PSScriptAnalyzerSettings.psd1`. 23 of the original 57 fail on 1.0.0; the 8 F1/F2 tests fail with the fixes removed.
- PaulBlart's security review ([reviews/paulblart-security-review-2026-12-13.md](reviews/paulblart-security-review-2026-12-13.md)): **F1 medium** (formula and hyperlink injection, CWE-1236) fixed: `= + - @` text wrapped in a `StringBuilder` (plain text cell, unchanged text) and `-NoHyperLinkConversion '*'` only when ImportExcel has it (7.8.5+), D10. **F2 low** (an existing file at the report path) fixed: exit 1 rather than merging into it, D11. **F3** docs done by Commela. **F7** canaries added to the three `-File` tests that lacked them. GitHub private vulnerability reporting is on.
- Lawra: standard GPL-2.0-only wording, copyright line `2025-2026`, README License, Trademarks and Personal data sections. Commela: comments, help and README pass (M3).
- `SECURITY.md` added; README has usage, exit codes and "Running the tests".

## Next steps

1. **Contesta:** audit the suite and do the official run on 5.1 and 7 (it's meant to be complete for this release). If her audit doesn't happen before release, remove her from the Contributors list in [README.md](README.md) and from the repo README credits.
2. **AD lab run with real ImportExcel 7.8.x** (the lab is shared with session orchestrator-77: ask it first). Check that `=`/`+`/`-`/`@` values stay literal text cells with unchanged text, that `-NoHyperLinkConversion '*'` binds, that an OutDir with brackets works with `Open-ExcelPackage`, and the exit codes under `powershell.exe -File` and `pwsh -File` (0 success, 1 failure).
3. **The human reviews:** D2-D11; the copyright start year 2025 (was the script published anywhere before 2025-05-21?); who runs the report, where (interactive or scheduled task), and who receives the workbook (personal data, D6).

## Proposals for the human (not implemented)

- Write "Never" / "At next logon" in "Password Expiration Date" instead of an empty cell (changes workbook content; D5).
- A safer default output folder, or a warning when OutDir is readable by everyone (D6).
- An opt-in `-PassThru` that writes the rows to the pipeline (D7).
- Raise the minimums to tested versions (`OZO` 1.9.1, `OZOAD` 1.1.1, `OZOLogger` 1.2.1, `ImportExcel` 7.8.x) as OZO-AD-Manage-Directory-Objects does.

## Done but unverified

- No run against a real directory or real ImportExcel in this repo; the F1 cell behaviour was verified with ImportExcel 7.8.10 in the sibling repo OZO-AD-Windows-Enumerate-Directory-Users, and the fake `Export-Excel` here models those rules.

## Open questions

- D2-D11, start year 2025, who runs the report and receives the workbook (step 3).
