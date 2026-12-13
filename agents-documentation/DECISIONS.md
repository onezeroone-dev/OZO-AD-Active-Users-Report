# Decisions

Append-only. Newest at the bottom. To change a decision, add a new entry that
supersedes the old one, and note that in the old entry.

## D1: Work on branch development for onboarding (2026-12-04)

- **Decision:** All onboarding work for this repo happens on the `development` branch.
- **Alternatives:** Working on `main`, or a dedicated `onboarding` branch.
- **Why:** Decided by the human 2026-12-04. Keeps `main` matching the released PowerShell Gallery version while agents add documentation and, later, tests and fixes. The human squash-merges into `main`.
- **Revisit if:** The human sets up a different branching model for this repo.

## D2: Exit codes 0 and 1; no enabled users is a success with a warning (2026-12-13)

- **Decision:** The script exits with 1 when a check fails, the users can't be read or the workbook can't be written, and with 0 otherwise. Finding no enabled users logs the warning "No enabled users were found, so no report was written." and exits with 0. It never needs a restart, so it never uses 3010. Under `-File` it calls `$Host.SetShouldExit(1)` because `#Requires -Modules ImportExcel` makes PowerShell ignore `exit 1` (powershell-pitfalls.md).
- **Alternatives:** Keep always exiting 0 (1.0.0); treat no users as a failure.
- **Why:** The house rule (0/1/3010) and the task; 1.0.0 gave a scheduler no way to see a failure. No users isn't an error in the script's own terms, and the template treats an empty list the same way.
- **Revisit if:** An operator relies on exit code 0 after a failure (unlikely; documented in the CHANGELOG and README).
- **For the human to review.**

## D3: -WhatIf and -Confirm guard the workbook write, with ConfirmImpact Low (2026-12-13)

- **Decision:** Keep `SupportsShouldProcess`, add `ConfirmImpact="Low"`, and wrap the Export-Excel call in `ShouldProcess`. The checks, the user query and the logging still run under `-WhatIf`.
- **Alternatives:** Remove `SupportsShouldProcess` (would break callers passing `-WhatIf`); leave it unused (1.0.0, where `-WhatIf` made the OutDir check fail and the script crash).
- **Why:** `-WhatIf` and `-Confirm` are opt-in switches the script already accepted, so making them do what they promise changes nothing for callers who don't pass them. `Low` means the default `$ConfirmPreference` (High) never prompts, and only a session set to Low would; the 1.0.0 default (Medium) would prompt sessions set to Medium.
- **For the human to review.**

## D4: Dependencies: declare OZOLogger, stop needing OZOFiles, keep the rest (2026-12-13)

- **Decision:** Add `OZOLogger` (unversioned) to `#Requires -Modules`; replace `Test-OZOPath` (in OZOFiles since OZO 1.6.0, never declared) with the script's own probe (`FileStream` with `CreateNew` and `DeleteOnClose`, the OZOFiles design); remove ImportExcel from `.EXTERNALMODULEDEPENDENCIES` so `Install-Script` installs it. Keep `OZO` 1.6.0 as the minimum, keep `OZOAD` unversioned and keep calling `Get-OZOADUsers` (a function in OZOAD 1.0.0, an alias in 1.1.0 and later), unrolling the single array that 1.0.0 returns.
- **Alternatives:** Declare OZOFiles too; require OZOAD 1.1.0 and call `Get-OZOADUser`.
- **Why:** 1.0.0 called `New-OZOLogger` (OZOLogger) and `Test-OZOPath` (OZOFiles) without declaring either, so it ran only where both happened to be installed. Every operator for whom 1.0.0 worked already has OZOLogger, so declaring it breaks no one. The own probe removes a dependency, ignores `-WhatIf` (Test-OZOPath returns False under `-WhatIf`), takes brackets literally and resolves relative paths against the PowerShell location.
- **For the human to review.**

## D5: Never-expiring and must-change passwords keep empty cells (2026-12-13)

- **Decision:** For `msDS-UserPasswordExpiryTimeComputed` of 0 (must change at next logon), `0x7FFFFFFFFFFFFFFF` (never expires), empty, or beyond the last valid date, "Password Expiration Date" stays empty, as in 1.0.0; and "Days Since Password Last Set" stays empty when the password was never set. Only the hidden error records that 1.0.0 added to `$Error` for each such user are gone.
- **Alternatives:** Write "Never" or "At next logon" (a change to the workbook's content).
- **Why:** Backwards compatibility: anything reading the workbook sees the same cells. Distinguishing the cases is a proposal for the human (see STATUS.md).
- **For the human to review.**

## D6: Default output folder stays the current location (2026-12-13)

- **Decision:** Keep `-OutDir` defaulting to `(Get-Location)`. Document the personal data in the help's `.NOTES` and in SECURITY.md, and ask Lawra about handling.
- **Alternatives:** Default to a protected folder (a breaking change to a default).
- **Why:** Changing a default needs the human's approval (global rule). Who runs the script and who receives the workbook is still unknown (onboarding plan, section 1).
- **For the human to review.**

## D7: No -PassThru for now (2026-12-13)

- **Decision:** Don't add the onboarding plan's optional `-PassThru`.
- **Why:** It's new behaviour that the human hasn't asked for; the task was a review and fixes. Easy to add later behind the switch.
- **For the human to review.**

## D8: Licence wording, copyright line and Sonic thanks left as they are (2026-12-13)

- **Decision:** `.COPYRIGHT` still reads "released under the terms of the GNU General Public License ("GPL") version 2.0.", with no copyright holder line and no GPL notice in `.NOTES`; README has no License or Trademarks section; the Sonic thanks is unchanged.
- **Superseded 2026-12-13:** Lawra then applied the standard wording and copyright line (`2025-2026`) and Commela added the README License and Trademarks sections; see the README.
- **Why:** The consultant's brief for this pass said to leave them. copyright-and-licensing.md says older repos get the standard wording ("Copyright (C) 2025-2026 Andy Lievertz. Released under the GNU General Public License, version 2 only (GPL-2.0-only).") when next touched, so this is open for Lawra and the human.
- **For the human to review.**

## D9: Unit tests run the real script file against fake modules (2026-12-13)

- **Decision:** Follow OZO-AD-Manage-Directory-Objects: `Tests/Support/OZOTestSupport.ps1` writes fake ActiveDirectory, ImportExcel, OZO, OZOAD, OZOFiles and OZOLogger modules into the TestDrive, puts them first on `PSModulePath`, turns module autoloading off and refuses to run unless every faked command resolves to a fake. In-process tests (`Script.Tests.ps1`) and `-File` child-process tests (`ExitCode.Tests.ps1`) run the real file, `#Requires` included; `File.Tests.ps1` checks it statically. OZOFiles is faked only so version 1.0.0 can run against the same tests (`Invoke-UnitTests.ps1 -ScriptPath`).
- **Why:** Tests the shipped file, not an AST extract, and needs neither RSAT, ImportExcel nor a domain.
- **For the human to review.**

## D10: Formula and hyperlink injection: plain text cells and -NoHyperLinkConversion (2026-12-13)

- **Decision:** Fix PaulBlart's F1 (CWE-1236). Before `Export-Excel`, any text cell that starts with `=`, `+`, `-` or `@` is wrapped in a `System.Text.StringBuilder` (`GetLiteralText`). ImportExcel writes any non-string object as the text of its `ToString()`, skipping its formula, hyperlink and number conversions, so the cell is a String cell with exactly the original text. `Export-Excel` gets `-NoHyperLinkConversion '*'` only when the installed `Export-Excel` has that parameter (added in ImportExcel 7.8.5), so older ImportExcel versions keep working. Dates and numbers are untouched; column names and order are unchanged. Revised the same day: the first version prefixed an apostrophe, which OZO-AD-Windows-Enumerate-Directory-Users found shows as part of the text in an .xlsx cell.
- **Alternatives:** An apostrophe prefix (OWASP's CSV advice): visible in an .xlsx cell, so the text would change. Write the cells through `-PassThru` and set `.Value` (and possibly a quote-prefix style) so no character is added: more code against EPPlus, which isn't installed here and can't be tested with the fakes. Neutralise only `=` (the only character ImportExcel turns into a formula): leaves `+`, `-` and `@` to become formulas when someone edits the cell in Excel.
- **Why:** Keeps the visible text unchanged and is testable with the fakes. ImportExcel 7.8.10 source (`Public/Export-Excel.ps1` lines 82, 322-339): `-NoHyperLinkConversion` is `[String[]]`, and `'*'` turns hyperlink conversion off for every column; nothing turns off the `=` formula conversion. **Verified** in OZO-AD-Windows-Enumerate-Directory-Users (its D5) with real ImportExcel 7.8.10 on 5.1 and 7: a wrapped `=1+1`, `-5` and `@x` are String cells with no formula. Not yet run with real ImportExcel in this repo (`Lab` run).
- **Visible effect:** only on cells that begin with those four characters, which no legitimate name, title, office or department in this report should: `=1+1` shows as text instead of a formula result, and `-5` or `+1` is text instead of a number. A full URL is plain text, not a link (ImportExcel 7.8.5 or later). Same approach as OZO-AD-Windows-Enumerate-Directory-Users D5.
- **Testing the `@` (and `+`, `-`) wrapping**, decided by Pshelly on the human's behalf after Contesta's audit: ImportExcel 7.8.10 only turns `=` into a formula, so for `@SUM(1,1)` (and `+1+1`, `-1+1`) the cell is the same text whether or not the script wraps it, and a test of the cell alone can't fail. The fake `Export-Excel` now records the .NET type of each value it receives (`InputTypes`); the tests assert that text starting with `= + - @` arrives as something other than `System.String` (the wrapper) and ordinary text, including number-like text, arrives as `System.String`. Alternative: accept `@` as untested defence in depth. **For the human to review.**
- **For the human to review.**

## D11: Refuse to write over anything already at the report path (2026-12-13)

- **Decision:** Fix PaulBlart's F2. Just before `Export-Excel`, if a file, folder or link (even a broken one) already exists at the report path, or the path can't be checked, log an error ("Failed to write <path>. A file, folder or link already exists at that path ...") and exit 1, without calling `Export-Excel`. Checked with `[System.IO.FileInfo]::new($Path).Attributes` (-1 when nothing exists; a link reports its own attributes: verified for a broken junction on 5.1 and 7, and tested; a broken symbolic link is inferred to behave the same, since creating one here needs Administrator rights).
- **Alternatives:** Overwrite (delete first): would follow or destroy whatever an attacker planted, and still race. Create the file with `CreateNew` first: depends on EPPlus accepting a zero-length file as new (unverified).
- **Why:** `Export-Excel` opens an existing workbook and keeps its other sheets (`Open-ExcelPackage`), so a planted file in a shared OutDir would merge attacker content into the trusted report. The name has one-second resolution and can only collide by accident if two runs start in the same second against the same folder.
- **Visible behaviour change (rare):** a second run in the same second to the same folder, which 1.0.0 would have merged into the first workbook, now fails with exit 1. Under `-WhatIf` the check doesn't run (nothing is opened). A small race remains between the check and `Export-Excel`.
- **For the human to review.**

## D12: The human approved the onboarding plan (2026-12-13)

- **Decision:** 2026-12-13: the human approved the onboarding plan (all unapproved plans approved, said 2026-12-13); the consultant decided open questions on the human's behalf, entries marked 'For the human to review'.
- **Why:** the human asked for the work to go ahead on best reasoning; D2-D11 record each choice so the human can reverse any of them.

## D13: The human approved D2-D11 and the copyright start year; who runs the report is the organisation's policy (2026-12-13)

- **Decision:** The human approved every decision marked **For the human to review** (D2-D11) as recommended, and the copyright start year 2025. Those entries stand as written; the "For the human to review" marks in them are now settled by this entry.
- **Who runs the report and receives the workbook (D6, personal data):** not this project's concern. The human: the organisation using the script decides, through whom it lets install and use the ActiveDirectory module; the script gives no more access to directory data than `Get-ADUser` itself. The help's `.NOTES`, SECURITY.md and the README Personal data section stay as they are.
- **Proposals not taken up (not built, kept for a later cycle):** "Never" / "At next logon" cells (D5), a safer default folder (D6), `-PassThru` (D7), raising the module minimums.
- **Why:** The human's review, 2026-12-13.
