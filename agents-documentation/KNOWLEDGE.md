# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

## Environment and commands

- There is **no test suite** and no test command yet. Proposed command once it exists: `Invoke-Pester -Path ./tests` from the repo root. **Verified** (2026-12-04): no `tests` folder, no `*.Tests.ps1` files in the repo.
- Lint: `Invoke-ScriptAnalyzer -Path . -Recurse` from the repo root. On 2026-12-04 (PSScriptAnalyzer 1.25.0, PowerShell 7.6.10) it reported 6 findings, all `PSAvoidTrailingWhitespace` at Information level. **Verified**. The low count is misleading: PSScriptAnalyzer checks little inside PowerShell classes, which is where all the logic lives. **Inferred**.
- The script parses without errors in PowerShell 7.6.10. **Verified** (2026-12-04, `[System.Management.Automation.Language.Parser]::ParseFile`).
- On the human's workstation `ZA-XPS-8940`, available modules on 2026-12-04: Pester 6.2.0 (and the inbox 3.4.0), PSScriptAnalyzer 1.25.0, OZO 1.7.0, OZOAD 1.0.0. **ActiveDirectory (RSAT) and ImportExcel are not installed there**, so the script can't run on the workstation and unit tests must stub those commands. **Verified** (`Get-Module -ListAvailable`).
- The human's AD lab (`~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`) is the place for live runs against real users. **Inferred** as the right venue; not used yet.

## Architecture and key facts

- One file, `ozo-ad-active-users-report.ps1`, version 1.0.0. A single class `OZOADActiveUsers` does everything from its constructor: validate environment, get users, write the Excel file, log. **Verified** (read 2026-12-04).
- `#Requires -Modules ActiveDirectory,ImportExcel,OZO (>= 1.6.0),OZOAD -Version 5.1`. The README lists the same modules. **Verified**.
- Users come from `Get-OZOADUsers -Enabled` (OZOAD module), with properties Department, GivenName, `msDS-UserPasswordExpiryTimeComputed`, Office, PasswordLastSet, SAMAccountName, Surname, Title. **Verified**.
- Output file: `<OutDir>\<ISO 8601 time>-<domain name>-OZO-AD-Active-Users-Report.xlsx` via `Export-Excel`. `.gitignore` excludes `*.xlsx`. **Verified**.
- Logging goes through `New-OZOLogger` (OZO module) and its `.Write(message, level)` method. **Verified** from the call sites; the logger's own behaviour hasn't been read. **Inferred** that it writes to the Windows event log like the other OZO scripts.
- The script declares `SupportsShouldProcess` but it only reads AD and writes a report file, and never calls `ShouldProcess`. **Verified**.
- The workbook holds personal data about every enabled user (names, account names, job titles, office, department, password dates). **Verified**.

## Pitfalls and fixes

- Line 64: `$this.Validates -eq $false` is a comparison, not an assignment, so `Validates` never becomes false. **Verified** by reading; same pattern exists in OZO-AD-Windows-Enumerate-Directory-Users.
- Line 89 calls `Get-ADDomain` a second time outside any `Try`, so the "dummy domain" fallback on line 81 is never used for the file name. **Verified** by reading.
- Line 91 calls `$this.ozoLogger.Log(...)` while every other call uses `.Write(...)`. **Hypothesis**: the logger has no `Log` method, so an unwritable `OutDir` throws instead of logging. Test by reading OZO's `New-OZOLogger` or mocking it.
- Line 116: `New-TimeSpan -Start $_.PasswordLastSet` when `PasswordLastSet` is empty (password never set, which the README says is expected). **Hypothesis**: produces an error or a misleading value per such user. Test with a mocked user whose `PasswordLastSet` is `$null`.

## Developed expertise

- `msDS-UserPasswordExpiryTimeComputed` is a FILETIME; `0` means "must change at next logon" and `0x7FFFFFFFFFFFFFFF` means "never expires". The script only checks `-gt 0`, so never-expiring passwords may hit `[DateTime]::FromFileTime` with the maximum value. **Hypothesis**: confirm the value AD returns and what `FromFileTime` does with it.

## Hypotheses to test

- See the three **Hypothesis** entries above; each becomes a Pester test in M4.
