# Security policy

## Supported versions
Only the latest release of OZO AD Active Users Report on the PowerShell Gallery gets security fixes. A fix comes as a new release there; to get it, run `Update-Script -Name ozo-ad-active-users-report`. `Update-Script` doesn't update the modules the script uses, so also run `Update-Module -Name ImportExcel, OZO, OZOAD, OZOLogger` to get fixes in them. Run both in an Administrator session if you installed with `-Scope AllUsers`.

## Reporting a vulnerability
Please report security problems privately, not in a public issue:

- **Preferred:** use GitHub's private vulnerability reporting: on this repository's **Security** tab, select **Report a vulnerability**.
- **Or by email:** alievertz@onezeroone.dev.

Say which release you used, what you found and how to reproduce it. Remove user names, computer names, domain names and anything else that identifies people or computers from the logs, reports and screenshots you send. This is a one-person project maintained in spare time: reports are read and answered as soon as possible, but there's no guaranteed response time, and fixes come with no warranty (see [LICENSE](LICENSE)).

## Risks accepted by design
Reports about these alone aren't treated as vulnerabilities.

- **The workbook holds personal data about every enabled user** (names, account names, job titles, offices, departments and password dates) and isn't encrypted. It takes the permissions of the folder it's written to, which is the current location unless you give `-OutDir`. Write it to a folder that only the people who need it can read; see "Personal data" in [the README](README.md#personal-data).
- **The script reads only what the account running it can read** in Active Directory. It makes no changes to the directory.

A way to make the script change the directory, write outside the output folder, or write a workbook with `-WhatIf`, is still worth reporting.
