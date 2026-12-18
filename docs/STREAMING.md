# Streaming work plan

## Scope and observations

ExcelJS 4.4.0 exposes the streaming classes on Node. In a local writer probe, committing a row freed all rows through its number. Repeat commits did nothing, older row access threw and subsequent rows kept increasing numbers. Committing a sheet closed it to additions. With no destination the final ZIP was available on the writer's stream. Buffered workbook document methods keep their original semantics.

## Writer

1. Keep the familiar synchronous row commit API and free the worksheet's references to committed rows. Reuse the document row serializer, styles, XML escaping and relationships. Retain merge bounds, hyperlinks, notes, explicit shared formula groups and optional dictionaries as metadata. For an unbounded workbook these can grow independently of the row data. Track dimensions before freeing cells. Reject page or row mutations that would refer back to committed rows.
2. A synchronous producer can outpace any asynchronous sink. Stage committed row XML in private, randomly named Node temporary files, one per sheet, with a bounded write buffer. This permits interleaving sheets and writing final column widths and dimensions before the rows. Disk usage grows with uncompressed XML. Row commit can block on local storage. No cloud upload or automatic publishing occurs.
3. On workbook commit, stream the header, staged chunks and footer of each worksheet through a ZIP writer. Respect writable backpressure, surface early close and I/O failures, and finish the archive exactly once. Stream and filename destinations avoid retaining the final archive. The in-memory destination necessarily keeps output bytes. Guard the browser bundle through conditional package imports. Validate options explicitly and document differences.
4. Release temporary resources on success, writer failure, cancellation and explicit disposal. A caller abandoning a writer should call abort or dispose. A process crash can leave temporary data behind. Never derive temporary paths from workbook names. Use a local generated large workbook to measure peak RSS and time, with the same options in each comparison.

### Current writer limits

The Node writer buffers up to 64 KiB of row XML per worksheet before spilling. A single row is serialized as a unit. Use `abort()`, an AbortSignal or asynchronous disposal to abandon output. File destinations can retain partial files on failure. Keep synchronous row commits short enough for your workload. Cancellation cannot interrupt synchronous work. Finish edits before committing. Retained row handles no longer affect serialized data. Set the date system before creating sheets and declare shared formula ranges before committing their masters.

Styles and shared strings are workbook options. Their dictionaries, links, notes, media, shared formula groups and other metadata can still grow with the workbook. Supplying no destination also retains the archive. Supplemental add methods seal the sheets and stage package entries for final output. ZIP comments, STORE and compression levels are supported. Timestamps are fixed, forceLocalTime has no effect and ZIP64 and additional zlib tuning are rejected. See [measured costs](BENCHMARKS.md).

## Reader

Stage the input ZIP under byte and time limits for random access to the directory and shared parts. Validate entries before expanding. Parse worksheet rows incrementally through a bounded async iterator, with cleanup on early return and cancellation. Check event order and modes against ExcelJS, including shared strings, links, styles and ignored entries. The buffered xlsx.read API stays separate. Measure both long and wide sheets, skipped data and slow consumers.

## Acceptance

Test sparse and interleaved sheets, commits, lifetime errors, abort, compressed and stored output, file and stream targets, slow and failed sinks, optional styles and shared strings, notes, links and formulas. Include ExcelJS and openpyxl readback, declarations, packed Node 22/24/26 and browser isolation. Publish measured resource use with commands and environment. Keep remaining gaps in FEATURES.md and the handoff.
