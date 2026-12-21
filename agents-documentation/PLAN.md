# Plan

## Goal

The script is understood, reviewed and fixed where needed, has documentation that meets the One Zero One (OZO) house style, and has an automated Pester suite that runs on a normal workstation with Active Directory and Excel mocked, so future releases to the PowerShell Gallery can be made with confidence and without breaking existing callers.

## Milestones

Legend: `[x]` done · `[~]` in progress · `[ ]` pending · `[-]` dropped

- [x] **M1: Understand the project**: what it does, its dependencies and its runtime assumptions are written down in KNOWLEDGE.md. First read done 2026-12-04; plan approved by the human 2026-12-13 (DECISIONS D12). Plan: [plans/ozo-ad-active-users-report-onboarding-plan-1.md](plans/ozo-ad-active-users-report-onboarding-plan-1.md), section 1.
- [x] **M2: Initial code review**: Pshelly's review and fixes, 2026-12-13 (version 1.1.0). Plan section 2.
- [x] **M3: Comments and documentation pass with Commela** (2026-12-13, Commela, with Lawra's licence wording and PaulBlart's F3): comments, comment-based help and README checked against the OZO house style. Plan section 3.
- [x] **M4: Automated test suite**: unit suite done 2026-12-13; Contesta's verdict green and sound the same day, and green again 2026-12-17 (94 tests). AD lab runs by Linny passed 2026-12-13 and 2026-12-16 ([LOG.md](LOG.md)). Plan section 4.

## Plan variants

| Plan file | Status | Notes |
|---|---|---|
| `plans/ozo-ad-active-users-report-onboarding-plan-1.md` | Approved 2026-12-13 | Written by Pshelly 2026-12-04; M2-M4 carried out 2026-12-13 on the consultant's brief while the human was asleep (decisions marked for review); approved by the human 2026-12-13 (DECISIONS D12). |
