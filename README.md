# OZO AD Active Users Report
Creates an Excel report of the enabled users in the current Active Directory domain.

## Description
The `ozo-ad-active-users-report` script gets every enabled user in the current Active Directory domain and writes one row for each to a new Excel (.xlsx) workbook in the output folder. It's for administrators who need a list of active accounts with their password age and expiry, for example for an audit or for HR.

The columns are Surname, GivenName, SamAccountName, PasswordLastSet, Days Since Password Last Set, Password Expiration Date, Title, Office and Department. The file name is the current local date and time (`yyyyMMddHHmmss`), a hyphen, the domain name and `-OZO-AD-Active-Users-Report.xlsx`.

Before it writes anything, the script checks that it can read the domain and that the output folder exists and is writable. Messages go to the Windows Event Log, and in an interactive session also to the console.

## Prerequisites
- Windows, with Windows PowerShell 5.1 or PowerShell 7. The script reads the directory with the rights of the account that runs it and needs no Administrator rights.
- The _ActiveDirectory_ module, included with the [Remote Server Administration Tools (RSAT) for Windows](https://learn.microsoft.com/troubleshoot/windows-server/system-management-components/remote-server-administration-tools).
- The [ImportExcel](https://www.powershellgallery.com/packages/ImportExcel) module, the [OZO](https://github.com/onezeroone-dev/OZO-PowerShell-Module) module, version 1.10.0 or later, the [OZOAD](https://github.com/onezeroone-dev/OZOAD-PowerShell-Module) module, the [OZOLogger](https://github.com/onezeroone-dev/OZOLogger-PowerShell-Module) module and the [OZOStrings](https://github.com/onezeroone-dev/OZOStrings-PowerShell-Module) module, version 1.5.0 or later. `Install-Script` installs these from the PowerShell Gallery if they're missing.

## Installation
This script is published to the [PowerShell Gallery](https://learn.microsoft.com/powershell/gallery/overview).

**To run it yourself,** install it for your own account; no Administrator session is needed.

With PowerShellGet 2.x, the version included with Windows PowerShell 5.1:

```powershell
Install-Module -Name ImportExcel, OZO, OZOAD, OZOLogger, OZOStrings
Install-Script -Name ozo-ad-active-users-report
```

With PSResourceGet, included with PowerShell 7.4 and later:

```powershell
Install-PSResource -Name ImportExcel, OZO, OZOAD, OZOLogger, OZOStrings
Install-PSResource -Name ozo-ad-active-users-report
```

**To run it from a scheduled task under another account,** install the script and its modules for all users, in the Program Files folder, by running the same commands with `-Scope AllUsers` in an Administrator PowerShell session. Otherwise the task account would run code from the installing user's profile, which that user, or anyone who can write to that profile, could change. Run the task as a dedicated account that isn't an administrator, not as SYSTEM, and always pass `-OutDir`, because a scheduled task's current folder is usually not where the report should go.

```powershell
Install-Module -Name ImportExcel, OZO, OZOAD, OZOLogger, OZOStrings -Scope AllUsers
Install-Script -Name ozo-ad-active-users-report -Scope AllUsers
```

## Syntax
```powershell
ozo-ad-active-users-report
    [[-OutDir] <String>]
    [-WhatIf]
    [-Confirm]
    [<CommonParameters>]
```

## Parameters
|Parameter|Description|Required|
|---------|-----------|--------|
|`OutDir`|Specifies the folder to write the Excel report to. Defaults to the current location.|No|
|`WhatIf`|Shows what would happen if the script runs. The checks still run, the users are still read and messages are still logged; no report is written.|No|
|`Confirm`|Prompts you for confirmation before writing the Excel report.|No|

## Examples
### Example 1: Write the report to the current location
```powershell
ozo-ad-active-users-report
```

This command writes the report to the current PowerShell location.

### Example 2: Write the report to a folder
```powershell
ozo-ad-active-users-report -OutDir "C:\Reports"
```

This command writes the report to `C:\Reports`.

### Example 3: See what would be written
```powershell
ozo-ad-active-users-report -OutDir "C:\Reports" -WhatIf
```

This command runs the checks, reads the users and shows the path of the report that would be written, without writing it.

## Outputs
The script writes one Excel workbook to the output folder and doesn't write objects to the pipeline. It sets these exit codes:

|Code|Meaning|
|----|-------|
|`0`|Success. This includes runs with `-WhatIf`, runs where you answered no at the `-Confirm` prompt, and runs that found no enabled users, which log a warning and write no report.|
|`1`|Failure: a check failed, the users couldn't be read, a file, folder or link already exists at the report path, or the report couldn't be written. The reason is logged. Version 1.0.0 always exited with `0`.|

These are the process exit codes when you start the script with `powershell.exe -File` or `pwsh -File`, for example from a scheduled task.

## Notes
- An empty Days Since Password Last Set cell means the password has never been set or must be changed at next logon. An empty Password Expiration Date cell means the password never expires or must be changed at next logon.
- Text cells that start with `=`, `+`, `-`, `@`, a tab or a carriage return, such as an Office value a user set on their own account, are written as plain text, so they show exactly as typed instead of running as a formula or becoming a number (a value such as `-5` stays text). Text that looks like a web address isn't turned into a link, with ImportExcel 7.8.5 or later.
- The script never writes over an existing file. If something already exists at the report path, it logs an error and exits with `1`.
- If the output folder's name contains `[` or `]`, the report is written normally and Excel opens it, but ImportExcel 7.8.10 can't read it back: `Import-Excel` and `Open-ExcelPackage` treat the path as a wildcard pattern and report that the file can't be found.

## Personal data
The workbook holds personal data about every enabled user: names, account names, job titles, offices, departments and password dates. It isn't encrypted, and it takes the permissions of the folder it's written to. The script runs entirely on your own systems and sends nothing to the author. Whoever deploys and runs it is responsible for the data it produces: write the workbook to a folder that only the people who need it can read, decide how long to keep reports, and delete old workbooks when they're no longer needed.

## Running the tests
The unit tests are in the `Tests` folder and use [Pester](https://pester.dev) 5.5 or later. Active Directory, Excel and the One Zero One modules are replaced with fakes, so the tests run on any Windows computer without a domain, and they refuse to run in an elevated session. The functions the script takes from the OZO and OZOStrings modules are read from their development copies, which must be cloned beside this repository (or in the folder named by the `OZO_DEV_MODULE_ROOT` environment variable); the tests never use copies installed from the PowerShell Gallery. One test file checks the real ImportExcel module when it is installed, and is skipped when it isn't. From the repository root, in a session that isn't elevated, run them in both PowerShell 7 and Windows PowerShell 5.1:

```powershell
pwsh -NoProfile -File .\Tests\Invoke-UnitTests.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1
```

To check the code with [PSScriptAnalyzer](https://learn.microsoft.com/powershell/utility-modules/psscriptanalyzer/overview), run:

```powershell
Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1
```

## Changelog
See [the OZO AD Active Users Report change log](CHANGELOG.md). To report a security problem, see [the security policy](SECURITY.md).

## License
Copyright (C) 2025-2026 Andy Lievertz.

This script is free software, released under the [GNU General Public License, version 2 only (GPL-2.0-only)](LICENSE). It comes with no warranty, to the extent permitted by law; see sections 11 and 12 of the licence.

## Trademarks
Microsoft, Active Directory, Excel, PowerShell and Windows are trademarks of the Microsoft group of companies. Claude and Claude Code are trademarks of Anthropic. This project isn't affiliated with, sponsored by or endorsed by any of these organisations; their names are used only to identify the software that the script works with or was built with.

## Acknowledgements
Special thanks to my employer, [Sonic Healthcare USA](https://sonichealthcareusa.com), who supports the growth of my PowerShell skillset and enables me to contribute portions of my work product to the PowerShell community.

This project was developed with Claude (Anthropic) through Claude Code, working as a consultant alongside the agents Pshelly (PowerShell code and tests), PaulBlart (security review), Commela (comments and documentation), Contesta (test audits and independent test runs), Linny (Active Directory lab testing) and Lawra (licensing review). The consultant and the agents are all Claude, run through Claude Code with different instructions. The maintainer, Andy Lievertz, directed and reviewed all of this work and remains responsible for it.
