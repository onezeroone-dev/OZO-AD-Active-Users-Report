# Security review: OZO AD Active Users Report 1.1.0 (uncommitted)

- **Reviewer:** PaulBlart (security), for the consultant
- **Date:** 2026-12-13
- **Scope:** branch `development`, working tree with Pshelly's uncommitted 1.1.0 (`git diff` against `b0bc283`, plus the untracked `SECURITY.md`, `PSScriptAnalyzerSettings.psd1` and `Tests/`)
- **Mode:** read-only; this file is the only one written

## Summary

No critical or high findings. One **medium** (Excel formula and hyperlink injection through the self-editable Office attribute), two **low** (a pre-existing workbook at the predictable report path is opened and kept; install scope and run-as guidance in the README), and four **informational** notes. The OutDir write probe is sound. The test harness is safe enough; one small gap in the child-process tests.

None of the findings is a regression: F1 and F2 exist in 1.0.0 too. None needs a change to defaults or adds friction for operators.

## Threat model (short)

- **Asset:** the workbook: names, account names, titles, offices, departments, password-last-set and expiry dates of every enabled user. Password age and "never expires" data helps an attacker choose accounts to spray. The directory itself isn't at risk: the script only reads.
- **Who runs it:** unknown (STATUS.md open question). Assumed: an IT operator interactively, or a scheduled task under a service account, writing to a local folder or a file share; the workbook goes to HR, audit or managers.
- **Adversaries:** (a) any authenticated domain user, who can edit some of their own attributes; (b) a user with write access to OutDir (shared folder); (c) whoever receives the workbook outside its intended audience; (d) supply chain: the PowerShell Gallery packages the script installs.
- **Entry points:** AD attribute values (data flows into cells), the OutDir folder (file system state), the Gallery dependency chain, the operator's own parameters (trusted; not a boundary).
- **Privilege:** the script needs no elevation. Reading these attributes needs only a domain account (Authenticated Users can read them by default; from memory, not checked in the lab).

## Findings

### F1 (medium): Excel formula and hyperlink injection through the Office attribute

- **Where:** `ozo-ad-active-users-report.ps1:242-250` (the `Select-Object ... | Export-Excel` pipeline); behaviour of ImportExcel `Public/Export-Excel.ps1` (master, module 7.8.10), lines 333-335 and 336-340.
- **Weakness:** CWE-1236 (Improper Neutralization of Formula Elements in a CSV File; the same class applies to xlsx written this way).
- **What I verified:** ImportExcel's `Export-Excel` writes any string value whose first character is `=` as a **formula** (`$ws.Cells[...].Formula = ($v -replace '^=', '')`), and turns any string that is a well-formed absolute URI into a clickable **hyperlink**, unless `-NoHyperLinkConversion` is given. The script passes neither safeguard. Microsoft Learn's page for the Personal-Information property set (`r-personal-information`) lists `physicalDeliveryOfficeName`, which is the Office column. Title and Department aren't in that set; `sAMAccountName` can't contain `=`.
- **From memory, not verified here:** the default user-object ACL grants SELF "Write Personal Information", so every user can set their own Office. Check in the AD lab with `dsacls` on a test user before relying on it.
- **Attack path:** an ordinary domain user sets their own Office to something like a `HYPERLINK` formula with friendly text ("Denver - see floor plan") pointing to a credential-phishing page, or to a formula that concatenates other cells of the report into a URL. The next report contains a live formula or link. The recipient (HR, audit, a manager) trusts a workbook IT produced and clicks it. DDE-style command execution is disabled by default in current Excel (from memory), so the realistic impact is phishing from a trusted document and leaking the report's contents, not code execution.
- **Impact:** credential theft or data leakage via a trusted internal document. Much of the leaked data is readable by any domain user anyway, which keeps this at medium rather than high.
- **Likelihood:** low to moderate: needs an insider or a compromised user account, but no special rights, and the payload waits for the next scheduled run.
- **Friction of the fix:** none for operators; the fix only changes cells that start with `=` or look like a URL, which no legitimate Office, Title or Department value does.
- **Fix direction (Pshelly):** pass `-NoHyperLinkConversion '*'` to `Export-Excel`, and neutralise a leading `=` in the string columns (Surname, GivenName, SamAccountName, Title, Office, Department) before export, so the value lands as text. ImportExcel has no switch to turn off the `=` conversion; options are prefixing a visible character (for example an apostrophe, which EPPlus stores literally), or writing those cells' `.Value` through `-PassThru`. Pshelly to pick the cleanest. Note it in the CHANGELOG as a security fix.
- **Test (Pshelly, Contesta to audit):** a fake user whose Office is `=1+1` and another whose Office is `https://example.invalid/`; assert that the row piped to the fake `Export-Excel` no longer starts with `=` and that the call carries `-NoHyperLinkConversion '*'`. Both assertions fail on the current code. A `Lab`-tagged live test with real ImportExcel would prove the cell type end to end.

### F2 (low): an existing workbook at the report path is opened and kept

- **Where:** `ozo-ad-active-users-report.ps1:131` (predictable name: local `yyyyMMddHHmmss`, domain name, fixed suffix) and `:250` (`Export-Excel -Path`); ImportExcel `Open-ExcelPackage.ps1` lines 22-34 open an existing file rather than replacing it.
- **Weakness:** CWE-367 (time-of-check to time-of-use) with a predictable file name; the effect is the attacker's content merged into a trusted output.
- **Attack path:** OutDir is a shared folder where other users can create files, and the report runs from a scheduled task at a fixed time. An attacker pre-creates a few workbooks named for the seconds around 06:00:00 with an extra sheet (phishing link, misleading data) or a crafted first sheet. Export-Excel opens that package, writes its rows into "Sheet1", and saves; the attacker's other sheets and objects survive into the report the recipient trusts. Whether EPPlus replaces the file (new owner, inherited ACL) or rewrites it in place (attacker stays owner and can read the personal data) I haven't verified; the second would be worse.
- **Likelihood:** low: needs an attacker-writable OutDir and a predictable start time. Shared report drops do exist, though.
- **Friction of the fix:** none: it fires only when a file of that exact name already exists, which never happens in normal use.
- **Fix direction (Pshelly):** immediately before `Export-Excel`, fail (log an error, exit 1) when `[System.IO.File]::Exists($this.excelPath)` or the path is a reparse point. The name stays the same, so callers aren't affected. Optionally create the target with `CreateNew` instead of the GUID probe, if EPPlus accepts a zero-length file as new (check).
- **Test:** pre-create the report file (the fake `Get-OZO8601Date` returns a fixed time, so the name is known); assert exit 1, no `Export-Excel` call and the file unchanged. Fails on the current code.

### F3 (low): README install scope and run-as guidance

- **Where:** `README.md:6-18` (Prerequisites and Installation).
- **Cross-repo pattern ("install with `-Scope AllUsers` in an Administrator session when the script runs elevated"): applies only conditionally here.** The script doesn't need elevation, so the recommended way to run it is as an ordinary account, and then a `CurrentUser` install is fine and needs no Administrator session. The pattern does apply when the script runs under a *different or more privileged* account than the one that installed it, typically a scheduled task under a service account, gMSA or SYSTEM: the script and its modules must then be in the AllUsers locations (Program Files, writable only by administrators), or whoever can write the installing user's profile can plant code that the task account runs (CWE-427, uncontrolled search path element).
- **Current text:** says "execute in an _Administrator_ PowerShell" without `-Scope`. With PowerShellGet 2.x the default scope is CurrentUser even when elevated (from memory), so this installs into the administrator's own profile, which helps neither case. Prerequisites also omit OZOLogger, and `Install-Script` installs the Gallery modules itself, so the separate `Install-Module` line is redundant.
- **Also:** if run as SYSTEM, the computer account reads AD and the default OutDir is the task's start folder (C:\Windows\System32 for SYSTEM, from memory), where local Users have read access; see F4.
- **Fix direction (Commela, Pshelly to confirm the commands):** say the script needs no Administrator rights; for interactive use, `Install-Script ozo-ad-active-users-report` (CurrentUser) is enough; for a scheduled task under another account, run `Install-Script ozo-ad-active-users-report -Scope AllUsers` in an Administrator session, run the task as a dedicated non-admin account, not SYSTEM, and always pass `-OutDir`. List OZOLogger.
- **Test:** documentation only; check that the files parse and the links resolve.

### F4 (informational): personal data and the default OutDir (D6)

- **Where:** `ozo-ad-active-users-report.ps1:62` (default `Get-Location`), `:56` (help note), `SECURITY.md` "Risks accepted by design".
- **Assessment:** I agree with D6 as decided: keep the default. The workbook takes the folder's ACL, which is the honest and predictable behaviour; most of its contents is readable by any authenticated domain user via LDAP by default (from memory), so the extra exposure comes mainly when the file leaves the domain or lands in a broadly readable folder. The SECURITY.md wording is accurate and well scoped.
- **On the STATUS proposals:** a "safer default folder" would break the default (needs the human) and buys little; a warning when OutDir is readable by everyone is complex (inherited ACEs, shares, Everyone vs Authenticated Users vs Domain Users) and would raise false alarms on legitimate shares. Possible-but-unlikely benefit against real friction: I don't recommend either. The README guidance in F3 (always pass `-OutDir` for scheduled tasks) covers the realistic case.
- **For Lawra:** GDPR handling of the workbook (retention, recipients, purpose); whether the README should carry a short data-handling note.

### F5 (informational): the OutDir write probe is sound

- **Where:** `ozo-ad-active-users-report.ps1:141-166`, mainly `:158`.
- **Assessment:** a random GUID name (not predictable, so it can't be pre-planted or linked), `FileMode.CreateNew` (never opens or truncates an existing file or follows an existing name), `FileShare.None`, `FileOptions.DeleteOnClose`, created with the operator's own rights. On a share, other users see at most a momentary empty `.tmp` file; nothing is written to it. A hard crash or power loss between create and close could leave an empty `.tmp` behind: harmless. The probe ignores `-WhatIf`, which is the right trade-off (D4) and writes no data. Provider check rejects non-FileSystem paths. It doesn't prove the later `Export-Excel` will succeed (quota, ACL change), but that failure is caught and logged at `:253-256`. No change needed; F2 is the real gap between check and write.

### F6 (informational): Gallery dependencies resolved at latest versions

- **Where:** `ozo-ad-active-users-report.ps1:2` (`#Requires -Modules`), `:14` (`.EXTERNALMODULEDEPENDENCIES ActiveDirectory`).
- **Assessment:** `Install-Script` installs ImportExcel, OZO (1.6.0 or later), OZOAD and OZOLogger at their latest Gallery versions. That's the normal Gallery model; pinning exact versions would block security fixes and cause version conflicts for operators, so don't. Raising the minimums to the tested versions (the STATUS proposal: OZO 1.9.1, OZOAD 1.1.1, OZOLogger 1.2.1, ImportExcel 7.8.x) is good hygiene and I support it.
- **Known vulnerabilities:** OSV query for `EPPlus` (NuGet, the library ImportExcel bundles) returned no records, nor did a GitHub Advisory Database query; ImportExcel's current manifest is 7.8.10. I'm not aware of an advisory for either, but ImportExcel isn't installed on this workstation, so I couldn't confirm which EPPlus build it ships (4.5.3.3 from memory).
- **Residual supply-chain risk:** a compromised Gallery account for ImportExcel or the OZO modules would reach every new install. For the human: keep MFA on the Gallery account and use scoped, expiring API keys (see `knowledge/powershell-gallery-publishing.md`).
- **Fix delivery:** SECURITY.md says to run `Update-Script`; as far as I recall it doesn't update the modules, so a fix in a module also needs `Update-Module`. For Commela to word, if confirmed.

### F7 (informational): test harness safety

- **Where:** `Tests/Invoke-UnitTests.ps1:27-31`, `Tests/Support/OZOTestSupport.ps1:93-96, 123-132, 170-179, 220-259`, `Tests/Support/OZOTestFakes.psm1:56-59, 70-88`.
- **Assessment:** good. Refuses elevated sessions (runner and support script), turns module autoloading off in-process, checks that every faked command resolves to the TestDrive fake before each run, statically checks that the script calls nothing outside an allowlist (`Tests/Unit/File.Tests.ps1:79-87`), and the fake `Export-Excel` refuses any path outside the TestDrive. The script under test is read-only against AD, so even a fake that failed to load would only cause read-only queries with the tester's own account.
- **Gap (low value, cheap):** the `-File` child processes (`Invoke-OZOChild`) rely only on `PSModulePath` order: autoloading is on in the child and PowerShell 7 may adjust `PSModulePath` at startup (unverified). The canary (the fake's call record) is asserted in the success, `-WhatIf` and failure tests, but not in "writes to the current folder by default", "no user is enabled" or "unexpected exception" (`Tests/Unit/ExitCode.Tests.ps1:176-185, 203-207`). Suggest Pshelly add the `Get-ADDomain|` canary to those three.
- **Tests not run by me** (Contesta's official run is next per STATUS). PSScriptAnalyzer: `Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1` in pwsh 7: no findings.

## Other checks

- **Secrets:** no gitleaks or osv-scanner on this workstation. `git log --all -p` grepped for password, API key, NuGetApiKey and secret patterns: nothing. The script handles no credentials.
- **Logging:** event log messages contain the report path and exception text; no personal data beyond the domain name.
- **Vulnerability handling:** `SECURITY.md` present and accurate; GitHub private vulnerability reporting is **enabled** (`gh api .../private-vulnerability-reporting` returned `{"enabled":true}`, so STATUS next step 6 is done). Secret scanning and push protection are on; Dependabot security updates are off (no manifests it could read, so no impact).
- **No CI** in the repo, so no workflow secrets exposure.

## Files read

- In full: `ozo-ad-active-users-report.ps1`, `SECURITY.md`, `README.md` (and its diff), `agents-documentation/STATUS.md`, `agents-documentation/DECISIONS.md`, `Tests/Invoke-UnitTests.ps1`, `Tests/Support/OZOTestSupport.ps1`, `Tests/Support/OZOTestFakes.psm1`, `Tests/Unit/ExitCode.Tests.ps1`, `PSScriptAnalyzerSettings.psd1`.
- Sampled: `Tests/Unit/Script.Tests.ps1` (OutDir and `-WhatIf` tests), `Tests/Unit/File.Tests.ps1` (command allowlist).
- External: ImportExcel `Public/Export-Excel.ps1`, `Public/Open-ExcelPackage.ps1` and `ImportExcel.psd1` on GitHub (master); Microsoft Learn, Personal-Information property set; OSV API; GitHub Advisory Database API.
- Not checked: the default SELF write ACL and Authenticated Users read access in the lab; EPPlus save behaviour on an existing file; PowerShellGet 2.x default scopes and `Update-Script` module behaviour (all from memory, flagged above).

## Open question for the consultant

Who runs the report (interactive or scheduled task, which account), where does OutDir live (local folder or share), and who receives the workbook? F2 and F3 depend on it.

## For Pshelly

F1 (fix and test), F2 (fix and test), F7 (canaries). Out of scope, functional: `Open-ExcelPackage` uses `Test-Path -Path` (wildcards), while the probe takes brackets literally; the bracket test passes only against the fake `Export-Excel`, so a `Lab` run with real ImportExcel and an OutDir like `Reports [1]` is worth doing.

## For Commela

F3 (README install scope, run-as account, `-OutDir` for scheduled tasks, OZOLogger in prerequisites); F6 (`Update-Module` alongside `Update-Script` in SECURITY.md, once confirmed).

## For Lawra

F4: GDPR handling of the workbook and whether the README needs a data-handling note. Whether the EU Cyber Resilience Act applies to a free, non-commercial Gallery script (likely not, your call).
