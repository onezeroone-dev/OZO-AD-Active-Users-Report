# Status: resume here

Last handoff: 2026-12-04

The project is in **onboarding**: agents have read it for the first time and set up this folder. No code or project docs have been changed. A first read already found several defects (listed in the plan, section 2) and confirmed there is **no automated test suite**, which the global testing standard treats as critical.

## Blocker

None.

## Next steps

1. Read the onboarding plan, [plans/ozo-ad-active-users-report-onboarding-plan-1.md](plans/ozo-ad-active-users-report-onboarding-plan-1.md), and confirm with the human that its scope and order are right.
2. M1: finish understanding the project (plan section 1), especially the behaviour of the `OZO` and `OZOAD` dependency functions (`New-OZOLogger`, `Test-OZOPath`, `Get-OZO8601Date`, `Get-OZOADUsers`). Record answers in KNOWLEDGE.md.
3. M2: Pshelly's initial code review (plan section 2). Start with `Invoke-ScriptAnalyzer -Path . -Recurse` from the repo root, then the manual checks listed in the plan.
4. M4 (can run alongside M2): propose and build the Pester suite in plan section 4, so each must-fix bug gets a failing test before its fix.
5. M3: bring in Commela for the comments and documentation pass (plan section 3).

## Done but unverified

- Nothing changed in code. The defects listed in the plan were found by reading only; none has been reproduced.

## Open questions

- Is the report used outside the human's employer, and who receives the workbook? (It contains personal data; see the plan's note for Lawra.)
- Should the default output stay the current directory, or move somewhere less likely to be shared?
