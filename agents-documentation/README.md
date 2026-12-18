# Agent documentation: OZO AD Active Users Report

A Windows PowerShell script (`ozo-ad-active-users-report.ps1`, published to the PowerShell Gallery as `ozo-ad-active-users-report`) that exports every enabled Active Directory user, with name, account, title, office, department and password age and expiry, to a dated Excel workbook.

These files carry project state between sessions. They're written for an
agent, but they're readable by the operator. They're maintained by the
`handoff` skill.

## Reading order for a new session

1. [STATUS.md](STATUS.md): where things stand and what to do next. Start here.
2. [PLAN.md](PLAN.md): goals and milestones, done and pending.
3. [KNOWLEDGE.md](KNOWLEDGE.md): facts, commands, pitfalls and expertise.
4. [DECISIONS.md](DECISIONS.md): why things are the way they are.
5. [SOURCES.md](SOURCES.md): research references.
6. [LOG.md](LOG.md): session history, if you need more context.

Approved plans are kept in [plans/](plans/), named
`<project>-<subject>-plan-<variant>.md`.

## Other project docs

- [../README.md](../README.md): user-facing description, prerequisites, installation and usage.
- [../CHANGELOG.md](../CHANGELOG.md): release history (1.0.0, 2025-05-21).
- [../LICENSE](../LICENSE): GNU GPL version 2.
- [../ozo-ad-active-users-report.ps1](../ozo-ad-active-users-report.ps1): the whole program, including its `PSScriptInfo` and comment-based help.

## Contributors

Agents who have worked on this project, with their role. Each handoff adds
anyone new. Commela builds the credits in the repo's root README from this
list, so keep it accurate and don't remove past contributors.

- Claude (consultant): onboarding setup and coordination
- Pshelly: PowerShell expert; onboarding plan, code review and fixes (1.1.0), unit test suite, missing tests from Contesta's audit (1.1.0); the switch to the OZO and OZOStrings module functions and its tests (1.1.1)
- PaulBlart: security review (1.1.0); asked for the test against the real ImportExcel (1.1.1)
- Lawra: licence, copyright and trademark wording; personal-data note (1.1.0)
- Commela: comments, help and README documentation pass (1.1.0); wording pass (1.1.1)
- Contesta: test audit and independent run of the 1.1.0 suite (2026-12-13: green and sound, 73 tests); test audit of 1.1.1
- Linny: Active Directory lab run with real ImportExcel 7.8.10 (1.1.0)
