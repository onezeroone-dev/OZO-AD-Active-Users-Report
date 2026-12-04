# Plan

## Goal

The script is understood, reviewed and fixed where needed, has documentation that meets the One Zero One (OZO) house style, and has an automated Pester suite that runs on a normal workstation with Active Directory and Excel mocked, so future releases to the PowerShell Gallery can be made with confidence and without breaking existing callers.

## Milestones

Legend: `[x]` done · `[~]` in progress · `[ ]` pending · `[-]` dropped

- [~] **M1: Understand the project**: what it does, its dependencies and its runtime assumptions are written down in KNOWLEDGE.md. First read done 2026-12-04. Plan: [plans/ozo-ad-active-users-report-onboarding-plan-1.md](plans/ozo-ad-active-users-report-onboarding-plan-1.md), section 1.
- [ ] **M2: Initial code review**: Pshelly's review, grouped must fix / should fix / consider. Plan section 2.
- [ ] **M3: Comments and documentation pass with Commela**: comments, comment-based help and README checked against the OZO house style. Plan section 3.
- [ ] **M4: Automated test suite**: there is none (critical). A Pester suite with mocked unit tests and a separate lab-only set. Plan section 4.

## Plan variants

| Plan file | Status | Notes |
|---|---|---|
| `plans/ozo-ad-active-users-report-onboarding-plan-1.md` | Draft | Written by Pshelly 2026-12-04; awaiting the human's approval. |
