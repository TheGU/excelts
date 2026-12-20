# npm release readiness

Reviewed 2026-12-20 against ExcelJS 4.4.0. The project is in [M4](ROADMAP.md#m4--scale-and-broader-compatibility). It is suitable for controlled local migration trials on copies of reports. Keep publishing disabled. A published prerelease requires a scoped compatibility promise and owner approval. Full compatibility requires the remaining roadmap checks.

## Current evidence

| Check                 | Result                                                                                                                                                                                                                                                                                                                          |
| --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Package               | Private, version 0.0.0. The package name is provisional. A read-only lookup returned npm E404 for excelts. This neither reserves the name nor establishes ownership.                                                                                                                                                            |
| Static API            | The [declaration inventory](API-GAPS.md) covers all 132 names, scanned members, 44 enum values and finite string choices. [Five migration fixtures](COMPATIBILITY.md#typescript-migration-fixtures) compile with both declarations. The call comparison flags two reader getters. Parameter and return types still need review. |
| Runtime               | The [runtime inventory](RUNTIME-GAPS.md) found all scanned Node exports and prototype names. See [worksheet stream limits](STREAMING.md#worksheet-row-streams). See [parser record limits](COMPATIBILITY.md#intermediate-records). See [part writer differences](COMPATIBILITY.md#individual-package-writers).                  |
| Examples              | The [README inventory](WORKFLOWS.md) tracks 116 headings and 99 fenced blocks. Each link identifies related evidence. Some examples still need direct comparisons.                                                                                                                                                              |
| Interoperability      | Local workbook comparisons use ExcelJS 4.4.0 and openpyxl. Packed smoke tests use Node 22, 24 and 26, a browser-like VM and Chromium. See the [handoff](HANDOFF.md) for exact versions.                                                                                                                                         |
| Scaling               | [Streaming benchmarks](BENCHMARKS.md) cover long and wide sheets. The [streaming lifecycle](STREAMING.md) requires temporary disk space and allows errors after rows have been delivered.                                                                                                                                       |
| Dependency advisories | On 2026-12-19, `npm audit --omit=dev --ignore-scripts` reported zero known vulnerabilities for the locked runtime dependencies. Repeat with fresh data before release. Code review and input handling tests are separate checks.                                                                                                |
| Package contents      | The [manifest check](../test/package-contents.mjs) compares npm's package file list to the current sources and compiler outputs. A clean offline rebuild produced a byte-identical copy of the tested pilot.                                                                                                                    |

The 292-test pilot was rebuilt from scratch. A fresh copy of the staged sources, built with Node 24.22.3, npm 11.19.1 and TypeScript 7.0.2, produced the same 528-file archive as the packed runtime checks. Reproduce from a clean checkout with `npm ci --offline --ignore-scripts`, `npm run build` and `npm pack --offline --ignore-scripts` using a populated npm cache. Compare the resulting archive with the saved pilot from the same revision and toolchain. The private guard remains in place.

## Before a public prerelease

- Choose and verify the npm name and publishing identity. Confirm license and attribution, maintainers, reporting channel, supported runtimes, changelog, release notes and rollback plan.
- Define the supported subset and known incompatibilities. Prioritize migration trials with sanitized workbooks, critical workflows and TypeScript consumers. Verify actual rendered results in the spreadsheet applications used by adopters.
- Review parsing limits, intentional deviations and potential data loss on re-export. Recheck advisories and dependencies. Review the exact package contents from a clean checkout and verify package documentation links.
- Rehearse the release process and provenance without publishing. Keep Actions manual. Require owner approval before changing the version, removing the private guard or publishing.

## Local pilot

Follow [local verification](../README.md#local-verification). With the tools installed, run `EXCELTS_PACK_OUT=excelts-pilot.tgz sh test/packed.sh` with the additional Node paths and Chromium configured for a full local matrix. Install the resulting file in an isolated consumer using `npm install --ignore-scripts --no-save /absolute/path/to/excelts-pilot.tgz`. Keep the original workbooks, compare the outputs and record type errors, lost metadata, unsupported behavior and resource use. The tarball is for testing and is not a release.
