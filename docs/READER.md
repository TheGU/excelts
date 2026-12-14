# XLSX reader design

**Proposed for M3.** ExcelTS currently writes files only. No reader or resource limits described here are available to callers yet.

## Scope and trust boundary

Treat every input byte as untrusted, including filenames, lengths, encoding, cell references, style indices, hyperlink targets, cached results and relationships. The first reader should accept a bounded byte array, construct an isolated workbook and replace the caller’s state only after all required parts validate. A failed or cancelled read must leave the prior workbook usable. Start with ordinary, unencrypted XLSX files using stored or deflated entries. Postpone file adapters until memory input is sound.

| Risk                              | Required behavior                                                                                                                                                                                                          | Small local acceptance test                                                                                                            |
| --------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| Excessive work or memory          | Validate limits before each allocation or append. Count actual decompressed bytes, XML tokens and model objects across the whole read. Stop and release resources on first failure.                                        | Override each budget with a tiny value and exercise below, at and one over its boundary.                                               |
| Corrupt or ambiguous ZIP          | Validate complete directory and entry boundaries, declared sizes, actual size and CRC. Reject ambiguous names, duplicates, overlaps, unsupported compression, encrypted entries and unsupported ZIP64.                     | Use tiny archives with missing footer, inconsistent metadata, repeated part or incorrect CRC.                                          |
| Unexpected I/O                    | Never extract to disk, follow external relationships, load entities or evaluate formulas. Resolve internal targets relative to their source part within the package. Preserve supported external hyperlinks as inert data. | Check ordinary relative targets and an external hyperlink with network and file adapters disabled. Reject targets leaving the package. |
| XML and graph complexity          | Require valid encoding and namespaces. Reject DTDs, entity declarations and malformed documents. Bound element depth, attributes, text and relationship traversal. Track visited parts.                                    | Exercise small invalid or deeply nested fixtures under low test limits.                                                                |
| Incorrect references or data loss | Check indices and types before use. Preserve sparse coordinates without allocating gaps. Never silently discard unsupported data on editing.                                                                               | Round-trip a small M1 report, the M2 orders example and a sparse sheet. Reject a missing style, string or required part.               |
| Accidental disclosure             | Typed errors identify the category, part and safe structural location. Never include full cell data, private paths or external URL queries in error messages.                                                              | Verify a synthetic private marker cannot appear in the error text.                                                                     |

## Starting budgets for experiments

These values are hypotheses for local measurement. They are not security guarantees. Validate the costs in Node and a browser worker before choosing public defaults. All counts are workbook-wide unless stated otherwise.

| Resource                   |                                                    Proposed initial ceiling |
| -------------------------- | --------------------------------------------------------------------------: |
| Compressed input           |                                                                      16 MiB |
| Archive entries            |                                                                       1,024 |
| Expanded bytes             |                                              16 MiB per entry, 64 MiB total |
| XML nesting and attributes |                                        64 levels, 64 attributes per element |
| XML elements               |                                                                   2,000,000 |
| Relationships              |                                                                      10,000 |
| Worksheets                 |                                                                         128 |
| Materialized cells         |                                                                     250,000 |
| Shared string entries      |                                                                     100,000 |
| Decoded text               |                 32,767 UTF-16 units per cell, 8 million across the workbook |
| Styles and merged ranges   |                                                              10,000 of each |
| Time                       | 10 seconds of elapsed work, with cancellation checks between bounded chunks |

A callback that runs after an unbounded allocation cannot enforce a memory limit. Measure peak resident memory on each prototype. A synchronous parser can also delay cancellation. Use a terminable worker for a hard deadline if the adapter cannot yield in bounded steps.

## Dependency decision and first experiments

The writer uses fflate 0.8.4. Its [streaming Unzip interface](https://github.com/101arrowz/fflate/blob/v0.8.4/src/index.ts) permits missing entry sizes and explicitly does not validate ZIP footers. Do not use streaming success as proof of integrity. Whole-archive decompression also allocates too early. Compare a directory-aware, maintained ZIP reader such as zip.js with fflate as a bounded decompressor behind a validated directory reader. Prefer a maintained implementation of archive validation over a custom ZIP parser.

Compare namespace-aware streaming XML readers, starting with saxes and sax. Inspect current maintenance, advisories, bundle size, licensing, DTD handling, limits before token callbacks and cancellation. Use isolated installations for experiments. Record the pinned versions and measurable results before selecting dependencies. No reader dependency has been added.

1. Build a tiny ZIP conformance harness and measure truncation handling, actual byte limits, CRC verification and cancellation. Run the same fixtures against each candidate.
2. Independently test XML event handling and bounded tokenization. Resolve package parts via content types and relationships, never by assuming the writer’s file layout.
3. Integrate the selected adapters behind an internal API. Verify resource accounting, rollback and deterministic error categories before adding public loading.
4. Compare values and formatting in ExcelTS, ExcelJS and openpyxl. Keep unknown content read-only or fail with a clear unsupported-feature error until preservation is implemented. Require explicit decisions for macros, external data, embedded objects and unfamiliar namespaces.

## Local adapter selection, 2026-12-14

The isolated npm audit reported no known advisories for the candidates on the test date. The maintenance dates below refer to npm metadata. They do not certify security.

- **@zip.js/zip.js 2.27.0** (BSD-3-Clause, December 2026) rejected missing footers and wrong CRCs in both stored and deflated samples. fflate 0.8.4 streaming returned the five bytes in all four corrupt cases. Select the native zip.js core reader with strict directory validation, signature and overlap checks, web workers disabled and a bounded writable sink. Its minified reader imports measured 134.8 KiB with esbuild 0.25.12. Load the reader lazily. Keep fflate for the existing deterministic writer.
- **sax 1.6.1** (BlueOak-1.0.0, July 2026) and saxes 6.0.0 (ISC, May 2022) handled namespaces, rejected mismatched tags and stopped at the throwing DTD and cancellation callbacks. With 4 KiB input chunks, sax emitted an 80 KiB text node in two parts of 69,632 and 12,288 characters. saxes emitted one 81,920-character token. Select sax in strict namespace and XML entity mode for earlier text delivery and more recent maintenance. The isolated minified bundles measured 21.6 and 27.5 KiB respectively. Bound input size and decoded output independently of the parser's internal buffers.
- Reproduce with `npm install --prefix "$prefix" --ignore-scripts @zip.js/zip.js@2.27.0 sax@1.6.1 saxes@6.0.0` in a separate directory, then run `node test/probes/zip.mjs "$prefix"` and `node test/probes/xml.mjs "$prefix"`. The ZIP probe checks a two-byte budget and cancellation before extraction. It does not measure hard memory ceilings or mid-inflate termination.
