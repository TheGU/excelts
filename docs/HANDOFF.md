# Session handoff

Updated 2026-12-14. M0 and M1 complete. Next milestone [M2, styles and richer exports](ROADMAP.md#m2--styles-and-richer-exports). Follow [AGENTS.md](../AGENTS.md) on resume. No hosted runs, publishing or destructive operations are needed.

## Resume here

Start by checking Git and running `npm run check` locally. The first M2 task is to establish date behavior before changing the public type. Compare serials for 1900-02-28 and 1900-03-01, a modern UTC timestamp with fractional days, and 1904-01-01 in both systems. Document differences between ExcelJS 4.4.0 and Excel's fictitious 1900-02-29. Decide how to represent the missing day explicitly.

| Status             | Owner            | Scope                                                                                     | Acceptance                                                                         |
| ------------------ | ---------------- | ----------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------- |
| Ready              | Reference worker | Date examples in a dedicated test fixture                                                 | Observed serials and expected results in UTC and a second time zone                |
| Ready              | Format worker    | Isolated tests for built-in and custom number formats                                     | Identify the minimum XML parts, indices and relationships for independent readback |
| Waiting for probes | Lead             | Decide the date contract, then integrate cell types, workbook properties and XLSX writing | Local suite, ExcelJS comparison, openpyxl readback and type checks                 |
| Queued             | Lead             | Remaining M2 tasks in roadmap order                                                       | Update this table before assigning the next independent tasks                      |

The lead records task status here. No active worker is required to resume. Reconcile partial changes with tests before reassigning a task. Use lower-cost workers for bounded assignments and keep integration review centralized.

## Last verified checkpoint

- The columns, rows, sheets and benchmark assignments were integrated and reviewed. See the [compatibility matrix](COMPATIBILITY.md) for each supported workflow and [architecture decisions](ARCHITECTURE.md) for mutation semantics.
- Node 24.22.3, npm 11.19.1, TypeScript 7.0.2. All 20 Node tests passed. `npm --offline run verify:local` included openpyxl 3.1.5. Both ExcelJS 4.4.0 workflows passed using the [isolated reference setup](../README.md#local-verification).
- [Packed consumer](../test/packed.sh) passed on Node 22.13.0, 24.22.3 and 26.15.0. esbuild 0.25.12 bundled the browser target without Node polyfills. The smoke test ran in a VM. [Benchmarks](BENCHMARKS.md) cover two export shapes in separate processes.
- No new package dependencies. GitHub Actions remains manual. The package is private pending explicit release approval.

## Open risks

- No desktop Excel, LibreOffice or real browser checks yet. Adopter workbooks have not been supplied. Use synthetic or approved sanitized fixtures.
- Buffered export blocks during compression. Iteration with `includeEmpty` can allocate many objects. Readers can interpret OOXML control escapes differently.
