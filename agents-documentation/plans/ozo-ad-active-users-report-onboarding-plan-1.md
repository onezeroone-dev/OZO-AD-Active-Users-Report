# OZO AD Active Users Report: onboarding plan (variant 1)

Status: **Done** 2026-12-13. M1 to M4 finished and v1.1.0 released; later work is in STATUS.md.

Author: Pshelly, 2026-12-04.

The script exports every enabled AD user to an Excel workbook. It is small
(128 lines, one class), published to the PowerShell Gallery at 1.0.0, and has
no tests. This plan brings it to the team's quality bar without changing its
behaviour for existing callers (same `-OutDir` parameter, same file name
pattern, same columns), per the global backwards-compatibility rule.

## 1. Read and understand the project (M1)

Read in this order:

1. `README.md` and `CHANGELOG.md`: the promised behaviour.
2. `ozo-ad-active-users-report.ps1`: `#Requires`, `PSScriptInfo`, help, the
   `OZOADActiveUsers` class, and the one-line entry point.
3. The dependency functions it relies on, at the installed versions
   (`Get-Command -Module OZO,OZOAD`, then read the source):
   `New-OZOLogger` (and its methods), `Test-OZOPath -Writable`,
   `Get-OZO8601Date -Time`, `Get-OZOADUsers -Enabled -UserProperties`.
   These repos are cloned under `~/Git/Orchestrator` if present; otherwise
   read the module files under the PowerShell module path.
4. ImportExcel's `Export-Excel` behaviour when the file exists or the
   pipeline is empty.

Questions to answer and record in KNOWLEDGE.md:

- Does the OZO logger have a `.Log()` method, or only `.Write()`? (Line 91.)
- What does `Get-OZOADUsers` return: `ADUser` objects or custom objects? Does
  it page through large domains, and does it query one DC or the GC?
- Which PowerShell editions does it claim? `#Requires -Version 5.1` allows 7;
  is ActiveDirectory used through the Windows PowerShell compatibility layer
  on 7, and does that work with `Get-OZOADUsers`?
- What does `msDS-UserPasswordExpiryTimeComputed` hold for "never expires"
  and "must change at next logon", and what does the report show for each?
- Who runs this and where (admin workstation, scheduled task)? Ask the human.

## 2. Initial code review by Pshelly (M2)

Scope: the script, its help and its `PSScriptInfo`. Not the OZO dependency
modules (problems found there go to "outside scope" at the end of the review).

What I'll run:

- `Invoke-ScriptAnalyzer -Path . -Recurse` (baseline on 2026-12-04: 6
  Information findings, all `PSAvoidTrailingWhitespace`). Because the logic
  lives in a class, PSScriptAnalyzer sees little of it, so the manual review
  carries most of the weight.
- The parser check on PowerShell 7 and on Windows PowerShell 5.1.
- `Test-ScriptFileInfo` on the script, to confirm the Gallery metadata is valid.

What I'll check by hand: error handling (terminating versus non-terminating,
`-ErrorAction Stop` inside every `Try`), `$null` handling for users with no
password set, the classic comparison traps, `Set-StrictMode`, exit codes for
scheduled use, output design (objects to the pipeline versus a file only),
`SupportsShouldProcess` that is declared but never used, 5.1 and 7
compatibility, and performance on a large domain (one query, filter left).

Findings already noted on first read (to confirm in the review):

**Must fix**

- `ozo-ad-active-users-report.ps1:64`: `$this.Validates -eq $false` compares
  instead of assigning, so the failure state is never recorded. Fix:
  `$this.Validates = $false`.
- `ozo-ad-active-users-report.ps1:89`: a second, unguarded `Get-ADDomain`
  call. If the first call failed, this one throws too and the fallback name
  on line 81 is never used. Fix: use `$this.adDomain.Name`.
- `ozo-ad-active-users-report.ps1:91`: `.Log(...)` instead of `.Write(...)`;
  likely throws a method-not-found error on the very path meant to report a
  bad `OutDir`.
- `ozo-ad-active-users-report.ps1:116`: `New-TimeSpan` with a `$null`
  `PasswordLastSet` for accounts whose password was never set.
- The script always exits 0, even when it fails, so a scheduler can't tell.

**Should fix**

- `SupportsShouldProcess` declared but never used. The script only writes a
  report, so either drop it or guard the file write with `ShouldProcess`;
  keep `-WhatIf` accepted either way so existing callers don't break.
- `.SYNOPSIS` says only "See description."; no `.EXAMPLE`.
- No `Set-StrictMode`.
- `msDS-UserPasswordExpiryTimeComputed` "never expires" value handling.

**Consider**

- An opt-in `-PassThru` that also writes the user objects to the pipeline,
  so the data can be reused without opening Excel.

## 3. Comments and documentation pass with Commela (M3)

Commela should look at:

- Every comment against the OZO house style (`# Determine if ...` above each
  `If`, one-line comments joined with semicolons). The script is close to it
  already; check the methods without a lead comment (e.g. `GetActiveUsers`).
- Comment-based help: real `.SYNOPSIS`, at least one `.EXAMPLE` that runs,
  `.OUTPUTS` describing the workbook, and `.NOTES` on the personal data the
  workbook contains.
- README: usage block shows `-OutDir` as mandatory although it's optional;
  "Empty cells ... indicates" grammar; add a credits section (consultant and
  the agents listed under Contributors in `agents-documentation/README.md`).
- CHANGELOG format consistency with the other OZO scripts.

## 4. Automated test suite (M4)

**CRITICAL finding: there is no automated test suite.** Per the global
testing standard this is listed with the critical findings until fixed.

Proposed Pester 5+ suite (Pester 6.2.0 is installed on the workstation):

- `tests/Unit/ozo-ad-active-users-report.Tests.ps1`: runs on any machine.
  ActiveDirectory and ImportExcel are not installed on `ZA-XPS-8940`, so the
  tests define stub functions for `Get-ADDomain`, `Export-Excel`,
  `Get-OZOADUsers`, `New-OZOLogger`, `Test-OZOPath` and `Get-OZO8601Date`
  before dot-sourcing or invoking the script, then `Mock` them. The
  `#Requires -Modules` line blocks running the script where the modules are
  missing, so the tests will load the script's AST and define the class from
  it (or the script is refactored, compatibly, so its logic sits in a
  function the tests can call). Pshelly decides which during M2.
- Cases: happy path (columns, file name pattern, row count); no users found
  (no file written, warning logged); `Get-ADDomain` failure; unwritable
  `OutDir`; user with `$null` `PasswordLastSet`; password never expires;
  password must change at next logon; `Get-OZOADUsers` throwing.
- Each must-fix bug gets a test that fails on the current code first.
- `tests/Integration/` tagged `Lab`: runs the real script against the human's
  AD lab (`~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`) and checks the
  workbook against known lab users. Excluded by default:
  `Invoke-Pester -Path ./tests -ExcludeTagFilter Lab`. Not started for this
  onboarding.
- Put the test command in the README and in KNOWLEDGE.md once it works.

## Teammates

- **Lawra**: the workbook is a list of every employee's name, account, title,
  office, department and password dates. She should advise on personal-data
  handling (where the file is written, retention, a note in the README) before
  the next Gallery release.
- **Commela**: M3, above.
- **Contesta**: once M4's suite is meant to be complete, she runs and audits it.
