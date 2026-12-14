# Session handoff

Updated 2026-12-14. M0 through M2 complete. Active milestone [M3, bounded XLSX reading](ROADMAP.md#m3--bounded-xlsx-reading). Follow [AGENTS.md](../AGENTS.md) on resume. Keep routine work local and GitHub Actions manual.

## Full compatibility objective

Mirror all ExcelJS 4.4.0 public features and declarations. Keep each missing or partial workflow visible until behavior, interoperability and types are verified. No release or hosted CI is authorized by this work.

## Resume here

Read [the proposed reader design](READER.md) and verify the checkout and baseline as described in AGENTS.md. The first concrete task is a tiny archive conformance harness. A successful streaming unzip cannot establish that the archive is complete. The installed fflate 0.8.4 explicitly omits ZIP footer checks. No reader implementation or dependency decision has been made.

| Status               | Owner      | Scope                                                      | Acceptance                                                                                           |
| -------------------- | ---------- | ---------------------------------------------------------- | ---------------------------------------------------------------------------------------------------- |
| Active               | ZIP worker | Isolated ZIP candidate probes and small synthetic fixtures | Compare valid, truncated and inconsistent files, byte limits, checksums and cancellation             |
| Active               | XML worker | Isolated namespace-aware XML candidate probes              | Compare event semantics, token bounds, DTD rejection and cancellation                                |
| Waiting for evidence | Lead       | Dependency decision, budgets and reader error contract     | Record versions, licensing, maintenance, local measurements and tradeoffs before adding dependencies |
| Queued               | Lead       | Transactional model loading and interoperability           | Failed reads leave the workbook unchanged. Verify M1 and M2 round trips locally.                     |

The inventory worker owns docs/FEATURES.md, comparing the public README and declarations with the current matrix. Lead owns measurable tracking and adapter integration. Start with isolated experiments in test/probes/ using temporary candidate installs outside the project.

## Last verified checkpoint

- M2 dates, immutable cell styles, dimensions, merges, frozen panes, formulas and external links are integrated. The two lower-cost workers completed their isolated fixtures and helpers. No workers are required to restart.
- Node 24.22.3, npm 11.19.1, TypeScript 7.0.2. All 37 Node tests, ExcelJS 4.4.0 comparisons and openpyxl 3.1.5 readback passed. Date tests ran under UTC and Asia/Bangkok. See [setup](../README.md#local-verification).
- [Packed consumer](../test/packed.sh) passed on Node 22.13.0, 24.22.3 and 26.15.0. esbuild 0.25.12 bundled the browser target and its smoke test ran in a VM.
- [Sample report](../examples/report.mjs) passed independent readback and a one-page PDF layout review with LibreOfficeDev 26.8.0.0.alpha0. See [compatibility](COMPATIBILITY.md) for intentional differences and [architecture](ARCHITECTURE.md) for decisions.
- No new dependencies. The package remains private pending explicit release approval.

## Open risks

- No desktop Excel or real browser checks yet. No adopter data supplied. Use synthetic or approved sanitized fixtures.
- Writing buffers the archive and blocks during compression. Explicit empty iteration materializes gaps. Merge lookup cost can grow with merge count. The [baseline](BENCHMARKS.md) predates M2.
- No workbook input is supported yet. Avoid claiming full compatibility or safety for untrusted files.

## Checkpoint

Candidate probes and inventory finished. See READER.md and API-GAPS.md. Lead now owns src/xlsx/reader/ and test/reader.test.mjs. First implement the limit/error contract, strict ZIP extraction and bounded XML events. Acceptance requires negative tests for truncation, size, cancellation and XML rejection. Then wire content types, relationships and transactional model loading. Keep the inventory reproducible from isolated reference packages.

Reader slice ownership: style worker implements src/xlsx/reader/styles.ts and test/read-styles.test.mjs for existing M2 styles. Relationship worker implements src/xlsx/reader/paths.ts and test/paths.test.mjs for internal relationship targets. Lead owns the shared XML contract, budget, loader, adapters and integration. First use tiny fixtures to verify bounds and directory handling, then test real workbook parts.
