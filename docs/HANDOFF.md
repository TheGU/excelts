# Session handoff

Updated 2026-12-14. M0 complete locally. Next milestone [M1, compatibility contract](ROADMAP.md#m1--make-the-compatibility-contract-explicit). Start at [AGENTS.md](../AGENTS.md) on every resume.

## Where to resume

1. Check the working tree. On a clean checkout install dependencies with `npm ci --ignore-scripts`, adding `--offline` when cached. Run `npm run check` locally. Reserve GitHub Actions for releases or important hosted checks. Address any failing baseline first.
2. Create `docs/COMPATIBILITY.md` with the current scope from the README and the workflows in `test/fixture.mjs`. Include links to the assertions and differences from ExcelJS 4.4.0.
3. Start with **column access**. Use ExcelJS to characterize `getColumn(1)`, `getColumn('A')` and lookup by key before and after changing widths. Capture key versus letter precedence and missing-column behavior. Plan the mutation contract before changing the immutable column definitions in `src/core/worksheet.ts`.
4. Acceptance for that slice is a passing differential test, typed consumer example, width readback and an updated matrix. Update this file before starting another slice.

## Last verified checkpoint

- Switched GitHub Actions to manual dispatch only. Verified the workflow triggers, matrix choices and timeout locally. `npm --offline run verify:local` and the isolated ExcelJS comparison passed. See [local verification](../README.md#local-verification) for setup. Trivy was unavailable and no dependencies changed.
- Node 24.22.3, npm 11.19.1, TypeScript 7.0.2. Clean install and `npm run check` passed. All 13 Node tests passed. The README example produced the expected three rows.
- [Reader checks](../README.md#contributing-and-resuming) passed using ExcelJS 4.4.0 and openpyxl 3.1.5. Both preserve empty strings in the shared string table. ExcelJS lost empty inline strings in an earlier experiment.
- `npm pack` followed by installation into an independent temporary project passed strict type checking, ESM buffer output and Node require. `npm audit` returned zero known vulnerabilities at the time of the check.
- No npm release. The tree has one runtime dependency, fflate. Keep the reference installation separate.

## Open risks

- Manual verification defaults to Node 24. The optional release matrix adds Node 22 and 26. Only Node 24 was exercised locally. Browser bundling, Excel desktop, LibreOffice and large workbooks remain unverified.
- Buffered writing blocks during compression. OOXML control escapes may display differently between readers. No import, styling or streaming support yet.
- No adopter workbooks are checked in. Use synthetic examples or explicitly approved, sanitized data.
