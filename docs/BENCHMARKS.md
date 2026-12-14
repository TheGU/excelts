# XLSX export benchmark

Run `npm run build && node benchmark/export.mjs` offline from the repository root. The script launches fresh Node processes for dense and sparse reports. To run without a subprocess launcher use `node benchmark/export.mjs dense` and `node benchmark/export.mjs sparse` separately. Set `BENCH_ROWS` and `BENCH_COLUMNS` to change the grid size.

Both cases generate 5,000 rows by 10 columns by default. The dense case fills every cell with a distinct string. The sparse case fills the positions where the zero-based row and column indexes sum to a multiple of 20. Remaining entries are undefined. The timer covers `writeBuffer()` only. Peak RSS includes runtime startup and report construction.

## Local baseline

One paired run on Linux x86_64 with Node 24.22.3 on 2026-12-14 gave these results.

| Case   | Populated cells | XLSX bytes | Write time | Process peak RSS in bytes |
| ------ | --------------: | ---------: | ---------: | ------------------------: |
| Dense  |          50,000 |    281,916 |  195.38 ms |                97,325,056 |
| Sparse |           2,500 |     26,797 |   23.21 ms |                54,042,624 |

Use repeated runs on the same machine for comparisons. CPU load, runtime version and allocator behavior can affect these measurements. They are illustrative and do not set performance limits.
