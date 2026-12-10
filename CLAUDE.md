# vbasplice

## Agent skills

### Issue tracker

Issues and specs live in GitHub Issues on `niko86/vbasplice`, driven through the `gh` CLI. See `docs/agents/issue-tracker.md`.

### Triage labels

The five default triage labels, unchanged: `needs-triage`, `needs-info`, `ready-for-agent`, `ready-for-human`, `wontfix`. See `docs/agents/triage-labels.md`.

### Domain docs

Single-context: one `GLOSSARY.md` at the repo root plus `docs/adr/`, both created when the first term or decision is settled. See `docs/agents/domain.md`.

## Constraints

- **Write as though the repository is already public.** It starts private and will be made public, and git history, issues, pull requests and release notes all go public with it. Nothing committed or posted may name an employer, a client, a colleague or a template. Publish aggregate counts, never names.
- **A VBA project carries identity.** Its `dir` stream records absolute paths to referenced libraries, often under a user's profile. Its `PROJECT` stream, the project name, the module names (document modules echo sheet names), string literals in the module sources, and the package's `docProps` (`dc:creator`, `cp:lastModifiedBy`, `Company`, `Manager`) can all name people, machines and organisations. In a sample of real projects, about two in three held e-mail-shaped strings and about two in five held `\Users\` paths. Never commit a `vbaProject.bin` or a macro package that Excel saved. Build fixtures by hand, in code, from literal streams. Before committing any binary, open it and confirm it holds none of these.
- **The test corpus is vendor material** and lives outside this repository, in the directory named by `VBASPLICE_CORPUS`. Never commit a corpus file, and never copy one into the repository, not even under a gitignored path. A test that needs the corpus skips when the variable is unset, and an unset variable says nothing about whether the corpus is on the machine.
- **Primary sources are the Microsoft Open Specifications**: [MS-OVBA] for the VBA project and its compression, and [MS-CFB] for the container. Other readers (oletools, for one) may be consulted for behaviour, under their licences, and their code is not copied. Licence-sensitive material such as decompiled code is never opened. Never run anything against a production system.
- **CI is one Linux `cargo test` job on push and pull request.** While the repository is private its Actions minutes are metered, and the suite needs no more than that job anyway. Release builds run only when someone starts them by hand, and nothing is scheduled.
- **Commits carry only the GitHub noreply identity** (`287100+niko86@users.noreply.github.com`), never a personal address.
- Read `GLOSSARY.md` for vocabulary and `docs/adr/` for decisions before designing anything. The feasibility research of 2026-12-10 is in `docs/research/`.

## Before the repository is made public

Do all of these, and record the outcome in the issue that tracks the change of visibility:

- Audit every blob on every ref: every zip entry and OLE stream of every committed binary, for `docProps` fields, absolute paths, e-mail addresses, and the names held in the maintainer's private notes.
- Audit every issue body, comment, pull request body, release note, the description and the topics, for the same.
- Confirm every commit author and committer is a noreply address.
- Turn on secret scanning and push protection, which a private repository on this plan does not offer.
