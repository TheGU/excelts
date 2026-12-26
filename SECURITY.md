# Security policy

Only the latest version on npm gets security fixes.

**Please do not open a public issue for a security problem.** [Report it in private](https://github.com/TheGU/excelts/security/advisories/new) instead. Add the version, what an attacker can do, and a small file or program that shows it.

## Files from untrusted sources

ExcelTS never runs macros or formulas and opens no links. It limits the size and structure of a file while reading, but the [default limits](docs/READER.md#default-budgets) are high enough for large reports. A small hostile file can still use much time and memory. For uploads and other files that you do not trust, lower the limits, pass `timeoutMs`, and read them in a separate process or worker.

Text that starts with `=` stays text in an XLSX file. In a CSV file, other programs can take such text as a formula. Check the values before you give the CSV file to others.
