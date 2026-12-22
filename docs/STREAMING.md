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

Use `await writer.addMedia()` to capture the bytes of registered image files before their paths change. This call leaves sheets open and can be repeated after registering more images. Workbook commit automatically stages pending images. Each image ID is packaged once. The promise resolves after staging, with no Archiver handles. Other supplemental part methods seal the worksheet set. ExcelJS returns an array of Archiver handles from addMedia and calling it explicitly before its automatic commit can emit duplicate entries.

The writer accepts `creator`, `lastModifiedBy`, `created`, `modified` and `lastPrinted`. Missing or empty author options default to `ExcelJS` as in ExcelJS 4.4.0. Pass your own names to identify the report's authors. Use valid Date objects. Creation defaults to the current time and modification defaults to creation. The constructor validates these options before opening the destination. The upstream runtime accepts these options even though its writer interface omits them. Assign company and manager directly on the writer before commit. ExcelTS [preserves both](../test/compare-scalar-reads.mjs) in the XLSX file. ExcelJS 4.4.0 streaming output drops these assignments.

A pending shared formula can refer to a committed master when the master declares its range. The writer retains its formula and coordinates in the existing group index until sheet commit, removal or abort. Earlier row and cell objects are released. A caller retaining an old cell cannot change the committed expression by editing it.

Styles and shared strings default to off. Each streaming worksheet may override the workbook’s useSharedStrings setting at creation. A sheet with the option enabled uses the same string table as every other enabled sheet. A sheet with the option disabled writes inline strings, even when the workbook enables sharing. Changing writer.useSharedStrings affects future sheets. Changing sheet.useSharedStrings affects every row released by the next commit, including earlier pending rows. Already committed rows stay as written. The archive omits the table, relationship and content type if no string uses it. The [worksheet comparison](../test/compare-sheet-options.mjs) and [switching comparison](../test/compare-string-switching.mjs) check both storage modes and cross-reader transfers.

The [writer field comparison](../test/compare-writer-fields.mjs) checks twelve transfers with inline, unused and emitted shared strings. The streaming sheet exposes a read-only `conditionalFormatting` list. Add or remove rules through the worksheet methods. Index removal updates the current list, while filtering or clearing replaces it. Sheet commit fills in missing priorities and captures the rules for serialization. Later list changes cannot alter that saved copy. ExcelJS exposes mutable objects. ExcelTS uses immutable rule snapshots.

The worksheet relationship ID `rId` stays undefined through sheet commit. Calling `addWorkbookRels()` or committing the workbook exposes the IDs used in both workbook XML and its relationships file. The first streaming worksheet gets rId3, or rId4 when the workbook actually emits a shared string table. The package writer reserves the theme slot even when no theme part is present. Document-mode relationship numbering is unchanged.

The read-only sheet flags startedData, hasComments and committed record the first row flushed, the first note flushed and successful sheet closure. An empty sheet can close with startedData still false. Aborting a pending sheet releases resources without marking it committed. Await workbook commit to confirm archive delivery.

Style and string dictionaries, links, notes, media, shared formula groups and other metadata can still grow with the workbook. Supplying no destination also retains the archive. ZIP comments, STORE and compression levels are supported. See [measured costs](BENCHMARKS.md).

Each streaming ZIP entry records the current UTC clock by default. Set `zip.forceLocalTime` to true for the local clock on the writer host. ZIP timestamps store no zone information. As in ExcelJS 4.4.0, they round down to even seconds and stop at the limits of January 1, 1980 and December 31, 2043. The central directory repeats the time from each local header even if the export spans a clock change. Workbook creation and modification metadata are independent. Streaming exports can differ at the byte level when the export clock changes. Buffered XLSX exports keep fixed entry times.

The default ZIP ends with a classic directory record. To match ExcelJS on ordinary workbooks, `zip.forceZip64` inserts a ZIP64 end record and locator immediately before that record. The writer checks the directory count, length and offset before adding these records. With the same compression method the entry bytes stay identical. As in ExcelJS, level zero selects STORE in a classic archive and uncompressed DEFLATE when ZIP64 is forced. Explicit STORE always wins. UTF-8 comments allow up to 65,535 bytes. Both modes still require fewer than 65,535 entries, each uncompressed entry below 4,294,967,295 bytes and a total archive smaller than that limit. The reader continues to reject individual ZIP64 entries and enforce its own [input limits](READER.md).

### Node compression settings

The streaming writer accepts `zip.zlib` settings at construction. Use `{ zip: { zlib: { level: 3, windowBits: 13, memLevel: 5, strategy: 1, chunkSize: 2048 } } }` to tune compression. The default encoder remains fflate for ordinary exports and level-only options. Additional numeric settings select Node's raw DEFLATE stream, with level 1 when no level is specified. STORE bypasses compression.

| Option        | Accepted values                                                                              |
| ------------- | -------------------------------------------------------------------------------------------- |
| `level`       | Integers from −1 through 9                                                                   |
| `chunkSize`   | Integers from 64 through 2,147,483,647 bytes. Larger buffers consume more memory per stream. |
| `windowBits`  | Integers from 8 through 15. Node treats 8 as 9 for raw DEFLATE.                              |
| `memLevel`    | Integers from 1 through 9                                                                    |
| `strategy`    | Default, filtered, Huffman only, run length or fixed codes (0 through 4)                     |
| `flush`       | No flush, partial, sync, full or block (0, 1, 2, 3 or 5)                                     |
| `finishFlush` | Finish (4)                                                                                   |
| `dictionary`  | Empty ArrayBuffer or view                                                                    |

Every compressed part must finish independently. A nonempty preset dictionary would require a reader to obtain matching bytes outside the XLSX. Finishing on each input chunk can end the entry prematurely, while an incomplete final flush can leave the entry unreadable. ExcelTS rejects those settings before opening the destination. Settings are copied once. Native compression awaits the destination and propagates cancellation and sink errors. See the [paired checks](../test/compare-zlib.mjs) and [large export verification](BENCHMARKS.md#node-streaming-and-document-exports).

### In-memory workbook output

When neither a filename nor a writable destination is supplied, the writer retains the complete ZIP in memory. Use `writer.stream.toBuffer()` for a copy of the unread bytes. Use `writer.stream.read(n)` to consume up to n bytes or omit the count for all remaining bytes. An empty read returns a zero-length buffer.

A pipe can be attached before or after commit. Delivery starts once the in-memory archive is complete. Node handles destination backpressure. The pipe consumes the remaining bytes, so finish any manual reads before piping. Use `unpipe(destination)` to detach or `pipe(destination, {end: false})` to keep a destination open. Await the workbook commit and observe destination errors and completion separately. For large reports, passing a writable directly to the constructor avoids retaining the ZIP and makes delivery part of commit.

### Worksheet row streams

The [worksheet stream](../test/worksheet-stream.test.mjs) accepts one or more complete UTF-8 row elements per write. Pass a string, Uint8Array or ArrayBuffer. Supply explicit row numbers above the current row count. Inline strings, ordinary values and formulas use the existing XML decoder and commit path. Per-call XML limits apply. The worksheet releases the committed rows. An invalid fragment aborts the workbook and disposes its spools.

The stream starts paused, as observed in ExcelJS 4.4.0. Pause state does not prevent writing. Calling end or committing the sheet emits zipped followed by finish once. These events mean the sheet is closed for editing. Await workbook commit for archive completion. ExcelTS keeps the raw spool private. Reading, piping, partial XML tokens across writes, external string or style indices and arbitrary worksheet markup are unsupported.

## Reader

The Node reader stages the complete compressed file or async byte source in a private file. The first row is available after input EOF, directory checks and required metadata. Worksheet and shared-string XML pass through an incremental decoder in chunks of at most 4,096 bytes. Pulling the next batch lets decompression continue. The XML decoder discards complete rows and keeps shared formula sources separately. [Input budgets](READER.md) apply to compressed bytes, declared and observed expansion, XML, cells, shared strings and time. The deadline includes consumer time. Stalled input waits observe abort and timeout. An input iterator under user control may ignore its return request.

Use nested async loops for backpressure. Finish a sheet before requesting another. Breaking either loop closes that iterator. The outer loop owns the archive and input file. Explicitly close any iterator you drive manually with `return()`. Temporary files are removed on completion, error or early return. Process crashes can leave files behind. A row can be delivered before later XML, CRC, cancellation or budget errors. Stage side effects separately if all-or-nothing processing matters. Ignored and skipped parts are not fully decoded or checksum-verified.

`read()` emits worksheet readers, row events on each sheet, a sheet finished event, then workbook end and finished events. Register listeners before reading. Error listeners handle failures. Without a listener the promise rejects. Use `entries: 'emit'` to observe entry types. `parse()` yields worksheet and hyperlink reader records. With `sharedStrings: 'emit'`, `parse()` yields individual `{ index, text }` records. ExcelTS adds non-enumerable `eventType` and `value` fields so the README switch also works. Spreading and JSON serialization preserve the ExcelJS 4.4.0 shape. The `value` is an index/text pair, with text either a string or a rich text object. In this mode `read()` emits a `shared-strings` callback per table entry before the indexed rows. ExcelJS skips these callbacks. Emit and ignore modes leave `{ sharedString: index }` values in cells. Resolve these before document export. Cached strings and styles, hyperlink caches, shared formulas, column definitions, package metadata and a single wide row all affect peak memory.

Hyperlink emit mode separates sheet references from relationship targets. Cache mode exposes references by address. Relationship events use the Hyperlink enum value. ExcelJS labels these as Styles. The reader exposes dimensions and columns as getters as observed at runtime, despite callable upstream declarations. Workbook, worksheet and hyperlink readers expose Node listener registration, prepend, removal, introspection, limits and custom events. A regular callback receives its public reader as `this`. Completion events have no arguments. Each reader delegates to its own Node emitter, so `reader instanceof EventEmitter` is false. Stream iteration reads rows and column metadata and does not reconstruct a document with tables, images, merges and notes. Use document import for editing.

The [Node event comparison](../test/compare-reader-events.mjs) checks `getMaxListeners`, `setMaxListeners`, `getEventListeners`, `listenerCount`, `once` and `on`. Set a limit on each handle separately or pass several to `setMaxListeners`. Zero disables limit warnings. Use Node's `once` helper for a promise and close an `on` iterator when you stop consuming events. The event iterator can queue rows in memory. Prefer direct worksheet iteration for pull-based row delivery.

The reader inherits the Node capture-rejection setting in effect when constructed. ExcelTS leaves that global setting alone. With capture enabled, an async listener rejection reaches the public reader's `captureRejectionSymbol` method if present. Otherwise Node emits the monitored error event. Install an error listener even when using `errorMonitor`. The monitor alone does not handle the error. Event emission does not await async listener completion.

## Acceptance

Test sparse and interleaved sheets, commits, lifetime errors, abort, compressed and stored output, file and stream targets, slow and failed sinks, optional styles and shared strings, notes, links and formulas. Include ExcelJS and openpyxl readback, declarations, packed Node 22/24/26 and browser isolation. Publish measured resource use with commands and environment. Keep remaining gaps in FEATURES.md and the handoff.
