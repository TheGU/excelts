# ExcelTS benchmarks

For the same-file comparison with ExcelJS 4.4.0, see [mixed worksheet imports](#mixed-worksheet-imports). Each section records its own workload and environment. Measurements from earlier builds are historical baselines.

## XLSX export benchmark

Run `npm run build && node benchmark/export.mjs` offline from the repository root. The script launches fresh Node processes for dense and sparse reports. To run without a subprocess launcher use `node benchmark/export.mjs dense` and `node benchmark/export.mjs sparse` separately. Set `BENCH_ROWS` and `BENCH_COLUMNS` to change the grid size.

Both cases generate 5,000 rows by 10 columns by default. The dense case fills every cell with a distinct string. The sparse case fills the positions where the zero-based row and column indexes sum to a multiple of 20. Remaining entries are undefined. The timer covers `writeBuffer()` only. Peak RSS includes runtime startup and report construction.

## Local baseline

One paired run on Linux x86_64 with Node 24.22.3 on 2026-12-14 gave these results.

| Case   | Populated cells | XLSX bytes | Write time | Process peak RSS in bytes |
| ------ | --------------: | ---------: | ---------: | ------------------------: |
| Dense  |          50,000 |    281,916 |  195.38 ms |                97,325,056 |
| Sparse |           2,500 |     26,797 |   23.21 ms |                54,042,624 |

Use repeated runs on the same machine for comparisons. CPU load, runtime version and allocator behavior can affect these measurements. They are illustrative and do not set performance limits.

## Node streaming and document exports

Run `npm run build` first. Each command below starts a fresh Node process. Set `BENCH_VERIFY=1` to check every generated value with openpyxl after timing. The streaming writer commits every row. Both cases generate six columns alternating unique strings and numbers, use inline strings, disable custom styles and write a compressed file at level six. Elapsed time includes generation and output. Peak RSS covers the Node process only. Temporary files are removed after the run.

One Linux x86_64 run on Node 24.22.3 on 2026-12-18 gave the following results. Other checks were running concurrently. Treat these as samples, not throughput guarantees.

| Command                                              |    Rows | XLSX bytes | Elapsed ms | Peak RSS bytes |
| ---------------------------------------------------- | ------: | ---------: | ---------: | -------------: |
| `BENCH_VERIFY=1 node benchmark/stream.mjs stream`    | 100,000 |  2,878,201 |      1,593 |    136,265,728 |
| `node benchmark/stream.mjs document`                 | 100,000 |  2,849,975 |      3,260 |    440,614,912 |
| `BENCH_ROWS=500000 node benchmark/stream.mjs stream` | 500,000 | 14,488,850 |      8,592 |    287,268,864 |

For the native compression path, run `BENCH_ZLIB=1 BENCH_VERIFY=1 node benchmark/stream.mjs stream`. On 2026-12-22 a single Linux x86_64 run with Node 24.22.3 wrote 100,000 rows by six columns in 968 ms, with a 3,135,801-byte archive and 124,370,944 bytes peak process RSS. Openpyxl checked all 600,000 values. The command uses level 3, windowBits 13, memLevel 5, strategy 1 and 2,048-byte chunks. The baseline and tuned samples were taken on different runs and do not establish a speedup.

Openpyxl checked all 600,000 values in the first case. Peak memory still grows. Include temporary disk capacity and retained metadata when sizing a workload.

## Worksheet snapshots during streaming

Run `BENCH_SNAPSHOTS=1 BENCH_VERIFY=1 node --max-old-space-size=96 benchmark/stream.mjs stream`. Every 10,000 rows the writer copies a corked worksheet snapshot, checks for the last committed row, compares each 32,769-byte read to the snapshot, overwrites the copy and clears the observation window. Openpyxl checks the complete result after timing. The old-space limit applies to the V8 heap. Node Buffers and the rest of the process also use memory.

One Linux x86_64 run on Node 24.22.3 on 2026-12-22 wrote 100,000 rows and verified 600,000 values. It took 1,274 ms to generate a 3,629,005-byte archive. Peak process RSS was 119,877,632 bytes. This measures ten bounded snapshots. Keeping a sheet corked through the entire report increases temporary storage and the allocation for each snapshot.

## Worksheet pipe and snapshot readback

Run `BENCH_PIPE=1 BENCH_SNAPSHOTS=1 BENCH_VERIFY=1 node --max-old-space-size=96 benchmark/stream.mjs stream`. This also pipes the sheet to a separate file with a one-byte writable high water mark. Python compares the copy with the uncompressed ZIP part in 64 KiB chunks before checking every cell with openpyxl.

On 2026-12-22, a Linux x86_64 run with Node 24.22.3 copied 34,334,139 XML bytes, wrote a 3,629,005-byte XLSX file and verified 600,000 values. Generation and output took 1,195 ms with peak process RSS of 151,932,928 bytes. Include space for the extra XML file when running the comparison.

## Changing string storage during export

Run `npm run build` and `node --max-old-space-size=96 benchmark/string-switching.mjs`. The [mixed string check](../benchmark/string-switching.mjs) alternates 25,000 unique identifiers with 25,000 labels from a set of five. It changes the setting after adding each row and before committing it. The check requires the writer to release each committed row, then streams the workbook back and verifies every value and the five-entry shared table. The 96 MiB flag limits V8 old space. It does not measure or cap total process memory.

## Repeated formats in streaming workbooks

Run `npm run build` and `node --max-old-space-size=96 benchmark/stream-styles.mjs`. The [style check](../benchmark/stream-styles.mjs) registers two formats, alternates them across 50,000 numeric rows and checks each released row. Half use whole-style assignments. The rest set a live font, edit it before commit and check reference identity. Both the writer and cached reader expose only those two format IDs and the default. Readback checks each value, number format and font. Node 22.13.0, 24.22.3 and 26.15.0 passed on 2026-12-22. The 96 MiB limit applies to V8 old space. The check makes no claim about total process memory.

## Shared document styles

Run `node --max-old-space-size=96 benchmark/shared-styles.mjs` after building. The [fixture](../benchmark/shared-styles.mjs) writes one gradient with 512 stops and builds a worksheet of 10,000 cells alternating between two formats. It checks that the two distinct style objects share one editable fill and that editing a stop changes every cell. A second case duplicates the bottom row of A1:XFD2. All 16,384 unmerged cells in the copy share the same master style and 512-stop fill. An insertion then moves the entire block down one row. The copied cells retain the shared style and the original follower row allocates no cells. Node 22.13.0, 24.22.3 and 26.15.0 passed on 2026-12-22. The 96 MiB bound is for V8 old space and covers import and access. It does not quantify peak process memory or re-export cost.

## Streaming reads

Set `BENCH_VERIFY=reader` to start a fresh Node process on the generated file. The child checks every row number, width and value as it iterates. The measurements below include staging and verification in that process. The reader uses its default limits.

| Command                                                                                  |    Rows | Columns | Read and verify ms | Peak RSS bytes |
| ---------------------------------------------------------------------------------------- | ------: | ------: | -----------------: | -------------: |
| `BENCH_VERIFY=reader node benchmark/stream.mjs stream`                                   | 100,000 |       6 |              4,889 |    221,364,224 |
| `BENCH_VERIFY=reader BENCH_ROWS=1000 BENCH_COLUMNS=300 node benchmark/stream.mjs stream` |   1,000 |     300 |              1,510 |    160,354,304 |

These are single Linux x86_64 samples with Node 24.22.3 on 2026-12-18. Skips and delayed consumers have separate regression coverage in [reader tests](../test/stream-reader.test.mjs).

## Mixed worksheet imports

A migration trial reported 13.85 s for ExcelTS 0.1.0 and 4.61 s for ExcelJS 4.4.0 on one ExcelJS export. Bypassing application compatibility code left 13.52 s. The trial used a custom ExcelJS importer and included application work. Its workbooks were unavailable here.

[This benchmark](../benchmark/worksheet-read.mjs) generates a separate file with the same mix of 950,000 numbers, 500,000 shared strings, 400,000 dates and 100,000 booleans. Two worksheets of 50,000 rows each contain 74,559,558 bytes of XML. Every read checks row order, width and each value, including date timestamps.

Linux x64, Node 26.15.1, two CPUs, three fresh processes per case, one reader at a time on 2026-12-31. The baseline is `043dde3` with sax 1.6.1. The installed 0.1.2 archive uses sax 2.0.1 and the [cell optimizations](ARCHITECTURE.md#xlsx-input--2026-12-14). On this file they cut median time by 60.4% on the complete XLSX. ExcelTS 0.1.2 took 9.1% less time than ExcelJS on the workbook and 12.8% less time than ExcelJS on the worksheet XML. The ranges overlap with ExcelJS for both operations. Inline text, formulas, prefixes or small chunks may see less benefit.

| Timed operation | Reader            |   Median |           Range | Median peak RSS |
| --------------- | ----------------- | -------: | --------------: | --------------: |
| Complete XLSX   | ExcelTS `043dde3` | 21.196 s | 19.785–22.573 s |         221 MiB |
| Complete XLSX   | ExcelTS 0.1.2     |  8.392 s |  5.995–10.574 s |         195 MiB |
| Complete XLSX   | ExcelJS 4.4.0     |  9.232 s |  8.501–11.895 s |         287 MiB |
| Worksheet XML   | ExcelTS `043dde3` | 19.760 s | 17.461–20.459 s |         253 MiB |
| Worksheet XML   | ExcelTS 0.1.2     |  5.744 s |   5.076–6.136 s |         224 MiB |
| Worksheet XML   | ExcelJS 4.4.0     |  6.590 s |   4.693–6.645 s |         332 MiB |

All timings include cell access and verification. Each streaming workbook reader starts with the same in-memory XLSX, a Blob for ExcelTS and a Node readable stream for ExcelJS. The worksheet timer starts with decompressed bytes and primed style and string caches. Both worksheet readers get identical 16 KiB chunks. Peak RSS covers the whole process, including setup. There was no 512 MiB container limit. Results describe this synthetic workbook and these readers. The original application still needs a repeat.

Set `reference` to the [isolated ExcelJS installation](../CONTRIBUTING.md#local-verification). Choose an unused file outside the repository. Generate once and reuse the same file for each version. For the baseline, copy the benchmark script into the `benchmark` directory of a separate build of `043dde3`.

```sh
npm run build
file=../mixed.xlsx
node benchmark/worksheet-read.mjs generate "$file" "$reference"
node benchmark/worksheet-read.mjs workbook "$file"
node benchmark/worksheet-read.mjs reference-workbook "$file" "$reference"
node benchmark/worksheet-read.mjs xml "$file"
node benchmark/worksheet-read.mjs reference "$file" "$reference"
```

## Whole-grid named range

The matrix check assigns a template before adding all worksheet coordinates in one rectangle. It removes and recreates the final point, verifies its independent metadata and confirms that the remaining rectangle requires no point records.

Run `npm run build` and then `node --max-old-space-size=64 benchmark/matrix.mjs`. This [scale check](../benchmark/matrix.mjs) names the entire grid, enumerates the last row, deletes E1048576 and truncates that row after column AO. A second whole-grid name tests deleting row 2, truncating after row 4 and replacing row 3 with A3. The XLSX round trip must preserve three rectangles per name and allocate no worksheet rows. A separate workbook enumerates 10,000 registered whole-column names and looks up the final row of 100 sampled grids. Both workloads passed on Node 22, 24 and 26 with a 64 MiB V8 old-space limit. This does not cap total process memory. Never use CellMatrix.map to enumerate this entire name because it visits every coordinate.

## Table commit checks

Run `npm run build` and then `node --max-old-space-size=512 benchmark/table.mjs`. The [table check](../benchmark/table.mjs) creates 25,000 rows with four columns including dates. The value column shares a font. Changing its color through C25001 must reach the header without overwriting a direct edit to that cell’s value on commit. The font getter runs once per proposed layout, three times in total. Editing the last Date in the draft and committing again must apply the draft, including the original value of C25001. This checks correctness under a V8 old-space limit. It makes no throughput guarantee.

## Rules and merges set in a loop

Run `npm run build` and then `node benchmark/cell-loops.mjs`. The [loop check](../benchmark/cell-loops.mjs) assigns 50,000 validation rules one cell at a time, looks up 50,000 cells without a rule and creates 10,000 merges on a sheet of 50,000 rows. Each step must finish within five seconds. On 2026-12-25 a Linux x86_64 run with Node 22.24.0 took 151 ms, 94 ms and 1,577 ms. Before the lookup by cell and by row, the first step alone took 26 seconds. With an index of merges by row, a later run the same day created the merges in 74 ms. ExcelJS 4.4.0 took 6,353 ms for the same merges.

## Many records in one file

Run `npm run build` and then `node benchmark/read-limits.mjs`. The [growth check](../benchmark/read-limits.mjs) loads files with many merges, validation rules, conditional rules, hyperlinks, names, areas of one name, tables or cell formats within the default limits. Each kind runs at one count and at four times that count. The larger file must take less than nine times as long. Comparing each record with all others would take 16 times as long.

One Linux x86_64 run with Node 22.24.0 on 2026-12-25, with other work on the machine, gave these load times. Peak RSS of the process was 1,114 MiB.

| Records           | Smaller count |    ms | Larger count |    ms |
| ----------------- | ------------: | ----: | -----------: | ----: |
| Merges            |       100,000 |   833 |      400,000 | 2,977 |
| Validation rules  |       100,000 | 1,477 |      400,000 | 6,106 |
| Conditional rules |        20,000 |   524 |       80,000 | 2,220 |
| Hyperlinks        |        50,000 | 1,866 |      200,000 | 6,942 |
| Names             |        20,000 |   290 |       80,000 |   849 |
| Areas of one name |        20,000 |    70 |       80,000 |   174 |
| Tables            |         1,000 | 1,034 |        4,000 | 3,743 |
| Cell formats      |        15,000 |   389 |       60,000 | 1,377 |

For the largest sheet, run `BENCH_VERIFY=reader BENCH_ROWS=1048576 BENCH_COLUMNS=10 node benchmark/stream.mjs stream`. It writes a sheet of full height and reads it back through the default limits. With Node 22.24.0 and other work on the machine, reading and checking all 10,485,760 values took 112 seconds with a peak RSS of 196,145,152 bytes. The time limit of five minutes counts only the part spent in the reader.

## References that move with the cells

Run `npm run build` and then `node benchmark/references.mjs`. The [reference check](../benchmark/references.mjs) inserts rows with and without `workbook.adjustReferences` and checks the last formula. One Linux x86_64 run with Node 22.24.0 on 2026-12-26, with other work on the machine, gave these CPU times.

| Edit                                             | Without, ms | With, ms |
| ------------------------------------------------ | ----------: | -------: |
| 1 insert, 100,000 separate formulas in 10 sheets |          58 |      287 |
| 100 inserts, 10,000 separate formulas in 1 sheet |       1,183 |    2,540 |
| 1 insert, 100,000 shared formulas in 10 sheets   |          54 |      355 |
| 100 inserts, 10,000 shared formulas in 1 sheet   |       1,904 |    5,143 |

An edit reads each formula once. A shared formula takes longer, because an edit inside the group gives some of its cells a text of their own.

## Insertion above a sparse merge

Run `node --max-old-space-size=64 --test --test-name-pattern="repeated insertion keeps tall merges" test/grid-editing.test.mjs` after building. The [test](../test/grid-editing.test.mjs) inserts twice above A2:XFD1048574. It checks the last row, rejects one more insertion, confirms that intermediate rows remain unallocated and resolves XFD1048576 back to A4. It passed on Node 22.13.0, 24.22.3 and 26.15.0. The 64 MiB limit applies to V8 old space. This check excludes XLSX serialization.
