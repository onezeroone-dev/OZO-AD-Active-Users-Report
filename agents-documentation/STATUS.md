# Status: resume here

**Released: v1.1.1** (2026-12-18, PR #3, merge `6225db9`, https://github.com/onezeroone-dev/OZO-AD-Active-Users-Report/releases/tag/v1.1.1),
consolidation Phase 4. **On the PowerShell Gallery, signed and verified**
(2026-12-18): the human published it with OZO-Publish-PowerShell 2.0.2; the
tool's `-VerifyOnly` says Verified, and the consultant's nupkg check passed
(id, version, Valid Sectigo signature with timestamp, script equal to the tag).

**1.1.1 on `development` (2026-12-16, not released):** Phase 2 of the Orchestrator function consolidation (`~/Git/Orchestrator/claude/plans/orchestrator-function-consolidation-plan-1.md`). The script uses OZO 1.10.0 and OZOStrings 1.5.0 (a new prerequisite) instead of its own copies; see CHANGELOG 1.1.1 and LOG.md. Tests: 83 passed, 7 skipped (ImportExcel not installed) on 7 and 5.1; 90 passed with ImportExcel 7.8.10. Next: Contesta audit; AD lab check of the workbook cells (Phase 3); release only after OZO 1.10.0 and OZOStrings 1.5.0 are on the Gallery (publication party); Commela for the README and help wording.

**v1.1.0 is released and on the PowerShell Gallery, signed and verified (2026-12-13):** the Gallery nupkg has the right ID and version, its signature is Valid with the recorded thumbprint `19427FB7...529D` and timestamped, and the script matches `git archive` of tag v1.1.0. This cycle is finished; nothing is waiting. The sections below describe the work before release.

Last handoff: 2026-12-13, third pass (consultant): the human approved every decision (D13). **Ready for merge-release**, which the human asked for right after this handoff; then the human signs and publishes 1.1.0.

Earlier pass: 2026-12-13, second pass (consultant, with Linny, Contesta, Pshelly and Commela)

Version 1.1.0 is on `development`, brought to the house standard on 2026-12-13 while the human slept; the human approved the onboarding plan the same day (DECISIONS D12). Not released or published. Open questions were decided on the human's behalf in [DECISIONS.md](DECISIONS.md) D2-D11, each marked **For the human to review**.

## Done

- Script reviewed and fixed by Pshelly (see [LOG.md](LOG.md) and CHANGELOG.md 1.1.0): exit codes, the three crash bugs from the onboarding plan, undeclared dependencies, `-WhatIf`, error records for never-set and never-expiring passwords, strict mode, help.
- Pester suite in `Tests/`: **73 tests** (Pshelly added 4 and new assertions after Contesta's first audit; was 69), all passing on PowerShell 7.6.11 and Windows PowerShell 5.1 (Pshelly's run, 2026-12-13); PSScriptAnalyzer clean with `PSScriptAnalyzerSettings.psd1`. 23 of the original 57 fail on 1.0.0; the 8 F1/F2 tests fail with the fixes removed.
- PaulBlart's security review ([reviews/paulblart-security-review-2026-12-13.md](reviews/paulblart-security-review-2026-12-13.md)): **F1 medium** (formula and hyperlink injection, CWE-1236) fixed: `= + - @` text wrapped in a `StringBuilder` (plain text cell, unchanged text) and `-NoHyperLinkConversion '*'` only when ImportExcel has it (7.8.5+), D10. **F2 low** (an existing file at the report path) fixed: exit 1 rather than merging into it, D11. **F3** docs done by Commela. **F7** canaries added to the three `-File` tests that lacked them. GitHub private vulnerability reporting is on.
- Lawra: standard GPL-2.0-only wording, copyright line `2025-2026`, README License, Trademarks and Personal data sections. Commela: comments, help and README pass (M3).
- `SECURITY.md` added; README has usage, exit codes and "Running the tests".

## Contesta audit, 2026-12-13

- **Re-audit verdict: green and sound.** 73/73 passed, exit 0, on Windows PowerShell 5.1.26100.9818 and PowerShell 7.6.11, Pester 6.2.0, unelevated. Script at `2ad9dac` plus Pshelly's uncommitted test changes.
- First pass (69 tests): green but hollow (narrow); 17 mutants, 13 killed, M03, M04, M14, M15 survived. Re-run on the new suite: all four killed on both editions. The fake's `InputTypes` is recorded from the raw piped values before the cell rules apply, so it's honest.
- Accepted untested: the `TestPathInUse` catch. It fails safe (refuses the path), and Contesta couldn't reach it: 5.1 returned -1, not an exception, for a 300-character path with long paths off.
- Note: the type check (`Script.Tests.ps1:203-204`) only checks for "not String", not for StringBuilder. That's enough, because the cell checks pin the visible text.

## Next steps

1. ~~The human reviews~~: done 2026-12-13 (DECISIONS D13): D2-D11 approved as recommended, start year 2025; who runs the report and receives the workbook is the using organisation's policy, not the script's. The proposals below weren't taken up.
2. **Optional, Lawra:** a quick look at the README Acknowledgements (Linny's name added, same form as before).
3. **Merge-release** when the human says so; then the human signs and publishes 1.1.0 to the Gallery. Ready from the test side: Contesta green and sound (73), AD lab run passed (Linny, 2026-12-13, LOG.md).

## Proposals (not taken up, 2026-12-13; kept for a later cycle)

- Write "Never" / "At next logon" in "Password Expiration Date" instead of an empty cell (changes workbook content; D5).
- A safer default output folder, or a warning when OutDir is readable by everyone (D6).
- An opt-in `-PassThru` that writes the rows to the pipeline (D7).
- Raise the minimums to tested versions (`OZO` 1.9.1, `OZOAD` 1.1.1, `OZOLogger` 1.2.1, `ImportExcel` 7.8.x) as OZO-AD-Manage-Directory-Objects does.

## Done but unverified

- AD lab run 2026-12-13 (Linny, LOG.md): all checks passed on 5.1 and 7 with real AD and ImportExcel 7.8.10 (formula text literal, no hyperlinks, `-NoHyperLinkConversion` binds, bracketed OutDir writes, exit codes 0/1, existing report refused). Not covered: `-WhatIf`/`-Confirm` in the lab, large directories.
- Workbook header spelling: **Inferred** `SamAccountName` (the AD object's own property name; `Select-Object` keeps it regardless of the case requested); not looked at in a real workbook.
- README note "Excel opens it normally" for a bracketed folder: from Linny's report, not recorded in a run. ImportExcel 7.8.10 failing to read it back is **Verified** (Linny).
- The `TestPathInUse` catch is untested (fails safe; Contesta accepted it).

## Open questions

- None.
