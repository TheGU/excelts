# Working on ExcelTS

## Start or resume

1. Read [the handoff](docs/HANDOFF.md) first. Run `git status --short --branch`, `git log -5 --oneline` and `git diff --stat`. Inspect staged and untracked files too. An interrupted session may have newer work than the handoff. Preserve it and reconcile the record with the checkout.
2. Read the active milestone in [the roadmap](docs/ROADMAP.md) and relevant decisions in [the architecture notes](docs/ARCHITECTURE.md). Check the latest user instructions. Treat Git and reproducible checks as evidence when they disagree with a note.
3. Use a supported Node version and `npm ci --ignore-scripts` on a clean checkout. Start with `npm run check` to distinguish existing failures from regressions. Read package scripts before changing tools.
4. Choose one small item from the active milestone. **Before editing implementation**, record the intended behavior, relevant files, acceptance check and first step in the handoff. Keep only one shared active plan. For concurrent branches keep each handoff on its own branch and reconcile at merge.

## Keep routine verification local

- Run `npm run check` for routine changes. Use `npm run verify:local` with openpyxl installed for XLSX changes. See the [offline instructions](README.md#local-verification) for setup, ExcelJS comparisons and optional Trivy scans.
- GitHub Actions minutes are limited. Keep workflows manual. Never trigger or rerun a hosted job for routine pushes, pull requests or handoffs. Reserve manual runs for releases or important checks that cannot be reproduced locally. Use the smallest sufficient matrix.

## Work in small verified steps

- Establish observed ExcelJS 4.4.0 behavior with a small example. Add a failing test for the desired outcome. Design from TypeScript types and workbook invariants. Avoid translating upstream internals file by file.
- Keep the model independent of formats, compression and file access. Put format logic in its codec. Test public behavior, invalid input, and any change to serialized output. Use synthetic data.
- Compare output semantically with an independent reader. Document intentional differences and limitations in the README. Record major design decisions and their tradeoffs in the architecture notes.
- Keep runtime dependencies few. Explain any new dependency, alternatives, runtime impact and maintenance cost. Keep reference packages outside the project. Never commit credentials, local workbooks, dependency folders or generated output.
- After each meaningful checkpoint, update the handoff immediately. An interruption can happen before the end of a turn. Note partial changes and the exact next check even if it currently fails. Keep passing changes in small reviewable commits when authorized.

## Leave a resumable checkout

- Run `npm run check` and the relevant interoperability checks. Record commands, outcomes, versions and skipped checks with reasons. Update milestone boxes only when their acceptance criteria pass.
- Replace outdated handoff details. Leave one concrete next action, remaining risks, and any blockers. Use repository-relative paths and reproducible commands. Git history holds earlier handoffs.
- Review `git diff --check`, staged changes and `git status`. Keep unrelated edits out of commits. Do not assume permission to push, publish or release from a prior session. Confirm remote state after any authorized push.
- Never depend on chat history, a particular agent, or a temporary directory for the only copy of a decision or test case.
