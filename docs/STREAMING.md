# Streaming XLSX files

For working examples, see [writing large workbooks](GUIDE.md#write-a-large-xlsx-file) and [reading rows](GUIDE.md#read-xlsx-rows). This document covers resource use, lifecycle and compatibility with ExcelJS 4.4.0.

## Scope and observations

ExcelJS 4.4.0 exposes the streaming classes on Node. In a local writer probe, committing a row freed all rows through its number. A repeated commit did nothing unless later rows were pending, which it also released. Older row access threw and subsequent rows kept increasing numbers. Committing a sheet closed it to additions. With no destination the final ZIP was available on the writer's stream. Buffered workbook document methods keep their original semantics.

## Writer

1. Keep the familiar synchronous row commit API and free the worksheet's references to committed rows. Reuse the document row serializer, styles, XML escaping and relationships. Retain merge bounds, hyperlinks, notes, explicit shared formula groups and optional dictionaries as metadata. For an unbounded workbook these can grow independently of the row data. Reject page or row mutations that would refer back to committed rows.
2. Send the first unfinished worksheet while its rows commit. Later worksheets wait for their turn, so callers can interleave rows. A synchronous producer can outpace any asynchronous sink, and a destination can be slow. Each worksheet therefore queues its committed XML, with up to 64 KiB in memory and the rest in a private, randomly named Node temporary file. Once the archive has read the whole file, the next bytes start over at its beginning. The file grows with uncompressed XML while a producer never yields, a sheet waits behind an earlier one or the destination is blocked. Row commit can block on local storage. No cloud upload or automatic publishing occurs.
3. Open the ZIP archive on the event loop turn after construction and add one part at a time. The root relationships come first, then the worksheets in creation order. Comments, drawings, tables, media, styles, strings and the workbook parts follow at workbook commit. The entry order and every uncompressed part depend only on the calls, never on their timing. Respect writable backpressure, surface early close and I/O failures, and finish the archive exactly once. Stream and filename destinations avoid retaining the final archive. The in-memory destination keeps output bytes until something reads them. Guard the browser bundle through conditional package imports. Validate options explicitly and document differences.
4. Release temporary resources on success, writer failure, cancellation and explicit disposal. A caller abandoning a writer should call abort or dispose. A process crash can leave temporary data behind. Never derive temporary paths from workbook names. Use a local generated large workbook to measure peak RSS and time, with the same options in each comparison.

Supply views when creating a sheet, for example `writer.addWorksheet('Report', { views: [{ state: 'frozen', ySplit: 1 }] })`. Both ExcelJS and ExcelTS [capture those settings](../test/compare-view-edits.mjs) at creation. The view array remains accessible. Replacing it throws, and later edits to entries leave output unchanged.

[Writer destination selection](../test/compare-writer-destinations.mjs) covers an explicit stream, a stream with a path, a stream with a throwing path getter, a file, implicit memory, an empty filename and a stream from the `readable-stream` package. A supplied stream takes priority, preserving any file at the fallback path. When no stream is supplied, use a nonempty filename to write a file. Empty and omitted filenames both select in-memory output. The [selection tests](../test/writer-destinations.test.mjs) check failures and cancellation before listeners are attached.

[Merged style output](../test/compare-stream-merge-styles.mjs) follows the commit boundary. With `useStyles: true`, committing row 3 of B2:D4 writes the formatted cells through D3. Closing the sheet or workbook flushes row 4 even when it was never accessed. The Node writer accepts `maxImplicitStyleCells` (5 million by default) for all generated style records across the workbook. Stored cells do not consume this budget. Exceeding it aborts the writer. As with other commit failures, an external destination may retain partial output.

### Live output

The [live output comparison](../test/compare-live-output.mjs) checks both libraries with a writable destination and a pipe from memory. Most of the archive arrives before workbook commit, and both libraries read the results. A server can pass an HTTP response as `stream` and its client receives rows while they are produced. Yield to the event loop between batches, for example by awaiting the next database page. Bytes cannot leave while synchronous code runs.

- The first bytes follow on the event loop turn after construction. Attach listeners and archive copies before that turn ends.
- Worksheet XML leaves in blocks of 64 KiB, as in ExcelJS. Compression can hold back more. Call `sheet.stream.uncork()` to release a partial block of a slow report.
- Only the first unfinished worksheet is sent. Commit each sheet as soon as it is complete so that the next one can follow.
- The end of a worksheet is written at its turn after sheet commit. A password that is still hashing holds it back. Pictures and tables are final at sheet commit. Adding a picture or removing a table afterwards throws.
- Streamed worksheets have no dimension element because it precedes the rows. ExcelJS omits it too. Both document readers calculate the used range from the cells.
- `writer.removeWorksheet(id)` works until the first block of that sheet has been handed to the archive. After that it throws and leaves the sheet in place.

A failed, closed or aborted destination stops the writer at once, even between two calls. Temporary files are removed. New rows throw, committing a row that was already pending throws the reason and `writer.commit()` rejects with it. Stopping the writer also destroys its destination if that has a `destroy()` method, as every Node stream, HTTP response and `readable-stream` does. The client of an aborted download then sees a broken connection instead of waiting for more. The [live output tests](../test/stream-live.test.mjs) cover these cases along with slow destinations and disconnecting clients.

### Current writer limits

The Node writer buffers up to 64 KiB of row XML per worksheet before spilling. The [worksheet observation buffer](#worksheet-row-streams) uses up to another 64 KiB per active sheet, plus temporary storage for corked overflow. A single row is serialized as a unit. Use `abort()`, an AbortSignal or asynchronous disposal to abandon output. Any destination can retain partial output on failure, since bytes leave before the commit. Keep synchronous row commits short enough for your workload. Cancellation cannot interrupt synchronous work. Finish edits before committing. Retained row handles no longer affect serialized data. Set the date system before creating sheets and declare shared formula ranges before committing their masters.

### Streaming worksheet lists

On a streaming owner, assigning `worksheets` stores an independent list. Use `writer.addWorksheet` and `writer.getWorksheet` to work with the actual output sheets. Consume uploaded sheets through reader iteration. Assigning undefined restores the default listing of registered tabs. The list can include foreign worksheets. Its type describes common methods. Retain the original handle for library-specific edits.

Both streaming classes now share a base separate from the document Workbook. As in ExcelJS, a streaming writer no longer passes `instanceof Workbook`. Test against `stream.xlsx.WorkbookWriter` instead. For functions accepting both kinds of workbooks, declare the union or use the methods you need in a structural type.

### Writer model assignment

The [comparison](../test/compare-writer-model.mjs) assigns a document workbook with a replacement tab before sheet creation, with a pending row, after row commit and after sheet commit. Both writers export the original sheet and values. In ExcelJS 4.4.0, `writer.model` starts undefined and retains the assigned object by identity. ExcelTS initially supplies a document snapshot. It validates assignments, stores a detached copy and returns fresh snapshots. The stored model can describe different worksheets from those that will be exported. Inspect live sheets with `writer.getWorksheet(id)`. An invalid model leaves the previous snapshot and streaming state intact.

ExcelTS also accepts a model with an empty worksheet list to configure themes or workbook names before adding sheets, staging media or starting finalization. Once the writer has sheets, even an empty assignment leaves them intact. See the [writer tests](../test/stream-writer.test.mjs) and [scoped names](../test/name-constants.test.mjs). Assigning a full document snapshot allocates space for its data. Use row commits for large reports.

### Writer startup

Awaiting `writer.promise` confirms that the default Office theme and root relationship XML have been prepared. It resolves to two undefined entries and leaves the sheet set open. The same promise is available after commit. A custom model theme overrides the default. Call `clearThemes()` to omit the part, relationship and content type. The [startup comparison](../test/compare-writer-startup.mjs) checks both readers and the [theme test](../test/office-theme.test.mjs) checks the generated palette and fonts.

Use `await writer.addMedia()` to capture registered images before changing paths or reusing buffers. Each pending entry is checked once when staged. Later edits to the registration or its bytes cannot change staged output. This call leaves sheets open and can be repeated after registering more images. Workbook commit automatically stages pending images. Each image ID is packaged once. The promise resolves to one reference to `writer.zip` per staged image. Other supplemental part methods seal the worksheet set. In ExcelJS, explicitly calling addMedia before automatic commit can emit duplicate entries.

The writer accepts `creator`, `lastModifiedBy`, `created`, `modified` and `lastPrinted`. Missing or empty author options default to `ExcelJS` as in ExcelJS 4.4.0. Pass your own names to identify the report's authors. Use valid Date objects. Creation defaults to the current time and modification defaults to creation. The constructor validates these options before opening the destination. The upstream runtime accepts these options even though its writer interface omits them. Assign company and manager directly on the writer before commit. ExcelTS [preserves both](../test/compare-scalar-reads.mjs) in the XLSX file. ExcelJS 4.4.0 streaming output drops these assignments.

Before the first row commit, [duplicating the last row of a declared shared formula group](../test/duplicate-shared-tail.test.mjs) extends its range. The streaming writer requires explicit bounds because it can release the master before seeing its followers. A pending shared formula can refer to a committed master when the master declares its range. The writer retains its formula and coordinates in the existing group index until sheet commit, removal or abort. Earlier row and cell objects are released. A caller retaining an old cell cannot change the committed expression by editing it.

Styles and shared strings default to off. Each streaming worksheet may override the workbook’s useSharedStrings setting at creation. A sheet with the option enabled uses the same string table as every other enabled sheet. A sheet with the option disabled writes inline strings, even when the workbook enables sharing. Changing writer.useSharedStrings affects future sheets. Changing sheet.useSharedStrings affects every row released by the next commit, including earlier pending rows. Already committed rows stay as written. The archive omits the table, relationship and content type if no string uses it. The [worksheet comparison](../test/compare-sheet-options.mjs) and [switching comparison](../test/compare-string-switching.mjs) check both storage modes and cross-reader transfers.

The [collection comparison](../test/compare-writer-collections.mjs) checks `writer.sharedStrings` and `writer.commentRefs`. The shared table exposes ordered `values`, a distinct `count`, `totalRefs` including repeats and `getString(index)` with zero-based indexes. Explicit `add(value)` returns the index and counts a reference even when a cell never uses the value. Register strings or rich text before workbook commit. ExcelTS keeps rich runs distinct by formatting. The first committed note on each worksheet appends its comment and VML part names to `commentRefs`. Removing a worksheet drops its pair. Held arrays stay live and read-only.

The [first row commit](../test/compare-column-capture.mjs) records column declarations, including widths, visibility, outline levels and styles. A blank row counts. Pending rows still see edits until the first flush. Changing the column format later can affect cells in later rows. An empty column list stays empty, and a sheet with no rows emits no column declarations. The default column width is a worksheet property captured at creation.

Sheet commit fixes the filter range, data validations, worksheet protection, row breaks and background image ID. Invalid filter or break edits abort the writer at commit. A `protect` call that is still hashing at sheet commit still reaches the file. Changing the background selection afterwards changes the getter, while the file retains the choice at commit. Media registration and byte capture still follow the workbook media lifecycle.

Supply worksheet properties such as tab color, outline summary settings, default row height and default column width at creation. Edits to `sheet.properties` remain visible to callers, but the saved worksheet uses the initial settings.

Set `fitToPage` when creating a streaming worksheet. The opening sheet properties already contain that flag. You can edit orientation, fit dimensions and margins until sheet commit. Print areas and repeated titles live in workbook names, so set those before workbook commit. ExcelTS supports streaming print grid lines even though ExcelJS omits them.

Edit `sheet.headerFooter` until sheet commit. You can assign the same settings object to multiple worksheets. The first sheet keeps its committed text when you edit a later sheet. Invalid flag or text edits cause commit to fail.

The [writer field comparison](../test/compare-writer-fields.mjs) checks twelve transfers with inline, unused and emitted shared strings. The streaming sheet exposes an editable `conditionalFormatting` list. You can also add or remove groups through the worksheet methods. Index removal updates the current list, while filtering or clearing replaces it. Sheet commit validates all edits, fills in missing priorities and captures the rules for serialization. [Later edits](../test/compare-conditional-edits.mjs) to lists, formulas or styles cannot alter the committed copy.

The worksheet relationship ID `rId` stays undefined through sheet commit. Calling `addWorkbookRels()` or committing the workbook exposes the IDs used in both workbook XML and its relationships file. The first streaming worksheet gets rId3, or rId4 when the workbook actually emits a shared string table. The package writer reserves the theme slot even when no theme part is present. Document-mode relationship numbering is unchanged.

The read-only sheet flags startedData, hasComments and committed record the first row flushed, the first note flushed and successful sheet closure. An empty sheet can close with startedData still false. Aborting a pending sheet releases resources without marking it committed. Await workbook commit to confirm archive delivery.

Style and string dictionaries, links, notes, media, shared formula groups and other metadata can still grow with the workbook. Supplying no destination also retains the archive. ZIP comments, STORE and compression levels are supported. See [measured costs](BENCHMARKS.md).

Each streaming ZIP entry records the current UTC clock by default. Set `zip.forceLocalTime` to true for the local clock on the writer host. ZIP timestamps store no zone information. As in ExcelJS 4.4.0, they round down to even seconds and stop at the limits of January 1, 1980 and December 31, 2043. The central directory repeats the time from each local header even if the export spans a clock change. Workbook creation and modification metadata are independent. Streaming exports can differ at the byte level when the export clock changes. Buffered XLSX exports keep fixed entry times.

The default ZIP ends with a classic directory record. To match ExcelJS on ordinary workbooks, `zip.forceZip64` inserts a ZIP64 end record and locator immediately before that record. The writer checks the directory count, length and offset before adding these records. With the same compression method the entry bytes stay identical. As in ExcelJS, level zero selects STORE in a classic archive and uncompressed DEFLATE when ZIP64 is forced. Explicit STORE always wins. UTF-8 comments allow up to 65,535 bytes. Both modes still require fewer than 65,535 entries, each uncompressed entry below 4,294,967,295 bytes and a total archive smaller than that limit. The reader continues to reject individual ZIP64 entries and enforce its own [input limits](READER.md).

### Style lookups

On a writer with styles enabled, `writer.styles.addStyleModel(style, cellType)` registers the same cell format used by committed rows. The optional cell type supplies the date format when a date has no explicit number format. Repeated formats share one ID. Explicit `addDxfStyle(style)` calls append separate conditional formatting records. Register formats before finalization. When styles are disabled, ordinary styles resolve to ID zero and dates use `dateStyleId`. The disabled writer returns an empty object for style lookups and rejects explicit differential styles.

The [reader XML comparison](../test/compare-reader-styles-xml.mjs) covers `reader.styles.xml`, `toXml()`, `toXml(null)` and `render(sink)`. The sink receives one `writeXml(text)` call. The `prepare` and `reconcile` hooks do nothing. Initial and ignored views start with default style XML. In cache mode the styles entry callback sees the initial view. After that entry, the reader exposes the validated stylesheet as UTF-8 text, including custom number formats. ExcelJS 4.4.0 can return `[object Object]` in place of format records. ExcelTS preserves the source text, which may include workbook-specific extensions. Treat it as untrusted data. Holding a view also retains its stylesheet bytes or decoded text. The reader resets to the initial view at the start of each parse.

The [writer XML comparison](../test/compare-writer-styles-xml.mjs) checks both style modes. `writer.styles.xml`, `writer.styles.toXml()` and `writer.styles.toXml(null)` serialize the current registry. These calls leave the writer open and earlier strings unchanged. Explicit registrations appear immediately. Row formats appear when the row commits. Conditional rules register their formats at sheet commit and table formats follow at workbook commit. Read after workbook commit for the final `xl/styles.xml`. Each call builds a new XML string, so avoid repeated reads in a large row loop.

Use `writer.styles.render(sink)` or `writer.styles.render(sink, null)` to write the same snapshot. ExcelTS calls `sink.writeXml(xml)` once with the entire document and returns undefined. ExcelJS uses multiple XML builder operations. The comparison uses the ExcelJS builder with both writers. A synchronous error propagates to the caller and leaves the writer usable. Returning a promise from the sink does not delay completion. A style registered during the callback appears in subsequent snapshots. The inherited ExcelJS hooks `prepare` and `reconcile` return undefined without inspecting their arguments in both modes. ExcelTS follows that behavior.

ExcelJS also accepts an internal transform model as a serializer argument. ExcelTS rejects caller-supplied models. Register cell or differential formats through the writer before finalization. The enabled ExcelJS manager exposes two [additional index fields](RUNTIME-GAPS.md#additional-names-with-styles-enabled) that ExcelTS keeps private.

Read registered formats with `getStyleModel(id)` and differential formats with `getDxfStyle(id)`. Missing records return null and undefined respectively. ExcelJS 4.4.0 throws on some lookups before its internal indexes exist. ExcelTS exposes immutable snapshots and permits lookup on a styles-enabled writer even after row release. A writer's differential record contains a number format string and its numFmtId when set. A reader returns that same shape for explicit registrations. Imported differential records instead contain a parsed `{ id, formatCode }` pair or null. Check `typeof record.numFmt === 'string'` before choosing how to read it.

[Reader registration](../test/compare-reader-style-registration.mjs) affects lookups and XML previews only. The initial view accepts both methods and keeps its registrations when the reader returns to ignore mode. A cached view rejects `addStyleModel`. It accepts `addDxfStyle` if the input contains at least one differential record. A custom number format also requires an existing custom format record. These restrictions follow ExcelJS 4.4.0. ExcelTS copies the input, avoids number format ID collisions and leaves registrations unchanged on error. ExcelJS can modify the supplied object or add a number format before throwing. Neither the source archive nor row decoding uses these additions.

Set the reader's styles option to cache to resolve number formats and dates. The reader exposes the workbook's default font, border and fill through explicit lookups. Ordinary row processing still uses the existing inheritance rules. Each cached read installs a new style table. Ignored reads use the initial view and skip input styles. See the [style comparison](../test/compare-stream-styles.mjs) and [local regressions](../test/stream-styles.test.mjs).

#### Writer storage and style caches

The [nested writer comparison](../test/compare-nested-writer-fields.mjs) checks both style modes before writing, after a row commit, after worksheet commit and after workbook commit. Each of the [twelve unmatched fields](RUNTIME-GAPS.md#unmatched-writer-fields) is a writable, enumerable, configurable own property in ExcelJS 4.4.0 when present. They are absent in ExcelTS. The upstream declarations omit these fields. The ExcelJS README documents reading and piping workbook bytes.

- Each ExcelJS stream holds a buffer list and a list of pipe destinations. The two position counters stayed at zero throughout this small example. On workbook commit the memory destination held one buffer and the worksheet held none. Use [workbook output](#in-memory-workbook-output) to read or pipe the ZIP. Use [worksheet pipes](#worksheet-xml-pipes) for XML copies. Code that inspects the internal queues cannot infer their contents from these operations.
- Both ExcelJS style managers expose XML handlers and a mutable format model. Enabling styles adds indexes and an object identity cache. The objects kept their identities across all four observations. Use [style registration and lookup](#style-lookups) to work with IDs and inspect the serialized XML for the format table. Mutating the caches directly could invalidate IDs already written to a worksheet.

Eight transfers check that each library reads the other writer's sheet and values as well as its own. The test checks the sheet relationship target and the number format with styles enabled. It uses the public stream read operation to get the bytes.

#### Reader style transforms

The [reader transform comparison](../test/compare-reader-style-transforms.mjs) isolates all nine extra ExcelJS methods on a new reader and a cached reader. The source workbook has a number and a date. The table describes the XML preview and the lookup of the date format at ID 1 after each call.

| ExcelJS method                                          | Initial view                                                           | Cached view                           |
| ------------------------------------------------------- | ---------------------------------------------------------------------- | ------------------------------------- |
| `init`                                                  | Unchanged XML and no date format                                       | One default record and no date format |
| `initIndex`, `parseOpen` on the root                    | Unchanged XML and no date format                                       | Unchanged XML and lookup throws       |
| `mergeModel` with a marker, `parseText` with whitespace | Unchanged XML and no date format                                       | Unchanged XML and date lookup works   |
| `parseClose` on the root                                | XML and lookup throw                                                   | Unchanged XML and date lookup works   |
| `reset`                                                 | XML and lookup throw                                                   | XML and lookup throw                  |
| `parse` and `parseStream` with the saved styles part    | Return the model, date lookup works and XML includes `[object Object]` | Same                                  |

The [field inventory](RUNTIME-GAPS.md#reader-style-helpers) counts four fields per view. ExcelJS exposes a transform map, model and index in both states. The initial view also has a WeakMap for registrations. The cached view has a parser slot set to undefined after completion. The index changes from serialization keys to a model cache. ExcelTS keeps this storage private and omits direct transform replacement. Replacing validated formats mid-read could invalidate the IDs already used by rows. Use the workbook reader with cached styles, inspect the XML, or add formats through [style lookups](#style-lookups). Code using those nine methods directly still requires migration.

#### Writer style transforms

The [transform probes](../test/compare-writer-style-transforms.mjs) call each of the nine remaining ExcelJS 4.4.0 methods on a separate completed writer with a date cell. Each probe checks a subsequent XML snapshot. The original XLSX bytes were saved before calling the method. The results apply to the specific inputs below.

| ExcelJS method                                                | Default writer                               | With styles enabled                                        |
| ------------------------------------------------------------- | -------------------------------------------- | ---------------------------------------------------------- |
| `init`                                                        | Replaces the formats with one default format | Same                                                       |
| `initIndex`, `parseOpen` on a style sheet root                | XML contains `[object Object]`               | Unchanged XML                                              |
| `mergeModel` with an extra field, `parseText` outside a child | Unchanged XML                                | Unchanged XML                                              |
| `reset`, `parseClose` on the root                             | Reading XML throws TypeError                 | Same                                                       |
| `parse` with events from the saved part                       | XML contains `[object Object]`               | Same                                                       |
| `parseStream`                                                 | Drains the supplied entry without parsing    | Parses the saved part, then XML contains `[object Object]` |

These operations switch or modify internal codec state. ExcelTS keeps them unavailable on the writer. Replacing a format table can invalidate IDs in rows already written. Use the streaming reader with `styles: 'cache'` to read styles. Its `defaultFont` is then the default font of the file. Register new formats on the writer and inspect the resulting XML with `render` or `toXml`. Direct manipulation of the transform model remains a compatibility gap.

### Archive observers

The [archive comparison](../test/compare-writer-archive.mjs) covers `writer.zip` with DEFLATE, STORE and forced ZIP64 output. Both libraries produce ZIP bytes from startup on. Register listeners and secondary pipes in the same turn as the constructor.

- `pointer()` counts generated bytes. Each `data` event carries a Buffer copied from the output. Each completed part emits `entry` with its name, file type, storage flag and source type, then `progress` with processed and total entry counts. The total counts the entries queued so far, as in ExcelJS, and is final at workbook commit. The file-system counters stay zero because images are staged separately.
- `pipe(destination)` returns the writable destination. Each additional sink receives its own copy. Attaching a new sink after the first byte throws, because its copy would be incomplete. ExcelJS delivers such a broken file without an error. A slow sink holds up the next chunk. The original destination remains attached. Repeated pipes to the same destination are ignored. `unpipe(destination)` releases a secondary sink even during a blocked write. Omit the argument to release all copies. Detached sinks and those using `{ end: false }` remain the caller's responsibility.
- `finalize()` calls workbook commit. The archive emits `finish` then `end`. Await commit for delivery to the primary output and all attached sinks that the writer ends. `abort()` cancels the workbook. A failed sink rejects commit and notifies registered `error` listeners.
- `addStyles()`, `addContentTypes()` and the other part methods seal the worksheet set and queue their part right behind the worksheets. Each part is written once. In ExcelJS a second call or the automatic commit repeats the entry.
- The documented ZIP options are separate from ExcelJS's third-party Archiver instance. ExcelTS omits Archiver plugins, raw input methods such as `append`, `file`, `directory` and `glob`, and general Node transform operations. Entry descriptors expose a subset of Archiver metadata.

### Node compression settings

When the constructor receives no `zip` object, `writer.zipOptions` is undefined. Supplying even an empty object exposes a stable read-only snapshot with the UTF-8 comment, STORE flag, time and ZIP64 flags and zlib options. The default level is 1 for streaming output. A level of −1 selects the encoder default. ExcelJS mutates the caller's object and includes additional Archiver settings. ExcelTS leaves the caller's settings intact and reports only the options used by its ZIP writer.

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

The ZIP settings take null for an omitted value, 0 or 1 for a flag and a numeric string for a number. ExcelJS accepts `level: '9'` as well, but compresses at level 1.

Every compressed part must finish independently. A nonempty preset dictionary would require a reader to obtain matching bytes outside the XLSX. Finishing on each input chunk can end the entry prematurely, while an incomplete final flush can leave the entry unreadable. ExcelTS rejects those settings before opening the destination. Settings are copied once. Native compression awaits the destination and propagates cancellation and sink errors. See the [paired checks](../test/compare-zlib.mjs) and [large export verification](BENCHMARKS.md#node-streaming-and-document-exports).

### In-memory workbook output

When neither a filename nor a writable destination is supplied, the writer retains the complete ZIP in memory. Use `writer.stream.toBuffer()` for a copy of the unread bytes. Use `writer.stream.read(n)` with a positive integer to consume up to n bytes. Both `read(0)` and `read()` drain the currently available bytes, including inside a readable listener. An empty read returns a zero-length buffer. Earlier ExcelTS builds left bytes untouched on a zero-sized read. Switch any such probes to `toBuffer()`. The [memory read comparison](../test/compare-memory-zero-read.mjs) checks complete and partial drains. A fresh stream and one drained with `read()` or `read(0)` return `null` from `toBuffer()`. A positive sized read that exhausts the available bytes leaves an empty buffer unless the writer ended on a 1 MiB boundary. On that boundary the snapshot is null. ExcelTS tracks the position without holding on to consumed blocks. Check `stream.toBuffer()?.length ?? 0` if only the unread byte count matters. Caller-supplied streams retain their own read semantics.

With no pipe attached, [memory output](../test/compare-memory-events.mjs) emits `data` before storing a chunk and `readable` afterward. Register listeners before calling `writer.commit()`. A data listener receives a copy and leaves the stored bytes available to read. A readable listener can consume bytes by calling `read()`. Check `paused` or `isPaused()` for the current state. Calling `pause()` suppresses data events only. Storage and readable events continue. Calling `resume()` enables future data events without replaying skipped chunks. A synchronous exception in either listener rejects commit and discards the remaining bytes.

The in-memory destination follows the [ExcelJS stream controls](../test/compare-memory-controls.mjs). Its read-only `bufSize` is 1,048,576 and `batch` is false. Custom destinations can omit both fields. Calling `cork()` twice and `uncork()` once leaves `corked` false. The flag controls buffering for pipes in ExcelJS. A corked ExcelTS output also holds back its pipes until `uncork()` or the end. A commit can finish while corked, even when the ZIP exceeds the writable buffer size. Unpiped data and readable events continue. Calling `setEncoding('hex')` records the label in `encoding` and keeps all ZIP bytes binary. To obtain text, convert the finished buffer explicitly.

A pipe can be attached before or after commit. It first receives the unread bytes, then each chunk as the archive produces it. An attached pipe suppresses both events while writing. Pausing data events leaves pipe delivery enabled. Finish any manual reads before piping. Use `unpipe(destination)` to detach or `pipe(destination, {end: false})` to keep a destination open. Await the workbook commit and observe destination errors and completion separately.

The memory output is also an async iterable. Use `await pipeline(writer.stream, destination)` from `node:stream/promises` or `for await (const chunk of writer.stream)`, before or after commit. In ExcelJS 4.4.0 the same pipeline fails with `ERR_STREAM_PREMATURE_CLOSE` after delivering the file. Cancelling the writer makes either reader fail, and a failed pipeline cancels the writer. A pipe or iterator consumes the bytes, so only one of them can be active at a time. A second reader throws.

A reader that keeps up holds memory use down to a few chunks. Commit never waits for a reader, so that callers can commit first and consume a PassThrough later. A slow reader therefore leaves compressed bytes in memory. For large reports, pass a writable directly to the constructor. It applies backpressure and makes delivery part of commit.

### Worksheet row streams

The [worksheet stream](../test/worksheet-stream.test.mjs) accepts UTF-8 row elements in one or more writes. Pass a string, Uint8Array or ArrayBuffer. Supply explicit row numbers above the current row count. Inline strings, ordinary values and formulas use the existing XML decoder and commit path. The worksheet releases each committed row. An invalid fragment aborts the workbook and disposes its spools.

The [split row comparison](../test/compare-worksheet-chunks.mjs) covers tag names, entities and UTF-8 characters across writes. Supply complete Unicode strings or use bytes for a split code point. Await each write. A successful write can leave a partial row in the parser. Complete it before committing an ordinary row, ending the stream or committing the sheet or workbook. Unfinished XML at those boundaries fails the export. Removing the sheet or cancelling the workbook discards unfinished data.

The [encoding comparison](../test/compare-worksheet-encodings.mjs) checks twelve cases across both writers and both readers. `write(text, encoding)` and `end(text, encoding)` use Node string encodings. Use utf8 or utf-8 for ordinary XML. For base64, base64url or hex, encode each byte chunk independently before writing it. Split the original bytes at any position, including inside a UTF-8 character. Do not split one encoded string at arbitrary character positions. Buffer, Uint8Array and ArrayBuffer inputs already contain bytes and bypass conversion.

The latin1, binary and ascii labels pack one byte per character. Characters above 255 are rejected. The utf16le, utf-16le, ucs2 and ucs-2 labels pack two bytes per code unit in little-endian order. These labels describe how to recover the original bytes from a string. The worksheet XML itself must still be UTF-8.

The [input checks](../test/worksheet-encodings.test.mjs) reject odd hex lengths, malformed Base64 padding, invalid characters and unknown string encodings. Base64 accepts both alphabets, optional padding, spaces, tabs and line breaks. ExcelJS uses Node's more permissive Buffer conversion. The source string is capped at 134,217,728 code units to allow two hex digits per byte. Each decoded write is limited to 64 MiB. A partial fragment shares the parser's XML limits and time limit of 5 minutes with its continuation through the first completed row. The time between two writes does not count. A new group of rows can then start with fresh limits.

A fragment may use the current writer’s [registered string and style IDs](../test/compare-worksheet-indexes.mjs). With styles enabled, obtain a cell or row style ID with `writer.styles.addStyleModel({ numFmt: '0.00' })`. For a shared string, pass the index from `writer.sharedStrings.add('Region')` in the value element of a cell with `t="s"`. The explicit index still works when the worksheet writes ordinary strings inline. Using an existing ID does not increment totalRefs. Finish registration before the row closes. An unknown ID aborts the export. Resolve shared strings from a different workbook to their values before copying them.

The [worksheet stream control comparison](../test/compare-worksheet-controls.mjs) checks eight transfers after explicit sheet commit or workbook auto-commit. The initial `encoding` is null. Calling `setEncoding('hex')` records the output label. It leaves ordinary UTF-8 XML and explicit per-write input encodings unchanged. A single `uncork()` clears `corked` even after multiple `cork()` calls. A corked sheet can still accept rows and finish. Its XML waits on disk until `uncork()`, a read or sheet commit.

The [worksheet destruction comparison](../test/compare-worksheet-destroy.mjs) checks four transfers across the two writers and readers. Each `sheet.stream.destroy(error?, callback?)` returns the stream and schedules a `close` event for the next Node tick, even after commit. A supplied callback runs immediately with the error or null. Without a callback, an error is emitted just before `close`. Attach an error listener when supplying an error. The `destroyed` flag stays false and ignores assignments.

Calling [`sheet.destroy()`](../test/compare-stream-sheet-destroy.mjs) on a WorksheetWriter or WorksheetReader throws `Invalid Operation: destroy`. This preserves committed rows, live handles and pending reads. Use `writer.removeWorksheet(sheet.id)` in ExcelTS to remove a worksheet before workbook finalization.

This notification leaves partial XML, buffered bytes and worksheet rows intact. A committed or cancelled worksheet stays closed. Use `sheet.commit()` to finish a sheet or `writer.abort()` to cancel the workbook and release temporary files. The [fragment tests](../test/worksheet-stream.test.mjs) cover errors, abort and interrupted XML. Independent [openpyxl readback](../test/readback.py) checks a row split inside a UTF-8 character across the notification.

The [snapshot comparison](../test/compare-worksheet-buffer.mjs) checks explicit and automatic commit through both libraries and reads every cell in the resulting reports. `sheet.stream.toBuffer()` returns a detached Node Buffer typed as `Uint8Array | null`. It initially contains the opening worksheet markup. The stream reports `batch` true and `bufSize` 65,536. A full block remains visible until the next byte starts a new one. `cork()` retains the current block and all subsequent bytes. `uncork()` clears the snapshot, even when already uncorked. It returns to null on completion, removal or abort.

The snapshot tracks write order. A raw fragment contributes its original decoded bytes, including incomplete characters. Commit older ordinary rows before submitting fragments to see them first. The workbook independently records validated rows in row number order. Widths, string storage and XML formatting affect block boundaries. The final worksheet also includes settings captured at commit. Use the output workbook for complete XML.

The archive takes the bytes that have left the snapshot. Corked overflow goes to a separate private temporary file. `toBuffer()` reads those bytes synchronously into a single allocation. Call `uncork()` periodically to bound disk and snapshot sizes. A normal uncorked write keeps only the final active block. [Spill tests](../test/spool.test.mjs) check repeated snapshots, later writes and cleanup.

Use `sheet.stream.read(n)` with a positive safe integer to consume up to n bytes from the observation window. Invalid sizes throw before consuming any bytes. An empty read returns a zero-length Buffer. A sized read that consumes all available bytes leaves a zero-length snapshot for a partially filled block and null at a full block boundary. Both `read()` and `read(0)` drain all remaining bytes and reset the window. A sized read can cross disk and memory blocks. It allocates only the returned bytes. The temporary file is removed once its last block is consumed, on reset or when the sheet closes.

The [worksheet read comparison](../test/compare-worksheet-read.mjs) demonstrates two differences from ExcelJS 4.4.0. Two successive eight-byte reads returned zeroes for the second slice in ExcelJS. Reading a sheet’s opening XML removed that data from the final ZIP entry. ExcelTS returns the original bytes and keeps the ZIP source intact even after consuming the entire window. Both libraries read back all 2,302 rows of the resulting ExcelTS workbook.

The stream starts paused, as observed in ExcelJS 4.4.0. Pause state does not prevent writing. Calling end or committing the sheet emits zipped followed by finish once. These events mean the sheet is closed for editing. Await workbook commit for archive completion. ExcelTS keeps the raw spool private. External string or style indices and arbitrary worksheet markup remain unsupported.

### Worksheet XML pipes

Use a dedicated Node writable for each copy. Attach before committing rows or draining the observation window for a full worksheet part.

```ts
import { createWriteStream } from 'node:fs';
import { stream } from '@thegu/excelts';

const writer = new stream.xlsx.WorkbookWriter({ filename: 'report.xlsx' });
const sheet = writer.addWorksheet('Report');
const xml = createWriteStream('report.xml');
sheet.stream.pipe(xml);
sheet.addRow(['Quarter', 'Total']).commit();
sheet.addRow(['Q1', 42]).commit();
await writer.commit();
```

The [pipe comparison](../test/compare-worksheet-pipe.mjs) checks 12 workbook transfers. In each implementation both early copies match the entire uncompressed worksheet entry. A destination added after row 1,100 in the example skips the first 65,536 bytes. A destination added while corked includes the retained blocks. Both `pipe(destination)` and `unpipe(destination)` return undefined. The latter releases a waiting drain and leaves the destination open. An argument-free `unpipe()` leaves destinations attached, as observed in ExcelJS 4.4.0.

Copies receive each block as the archive takes it, so a sheet that waits for its turn delivers nothing yet. The worksheet finish event can occur before any copy is written. A destination removed before the sheet's turn gets no bytes. Repeated registration of the same destination on one sheet makes one copy. New destinations must be attached before the sheet closes.

A late attachment starts at the first unread byte offset of the observed window. After a complete drain or uncork between rows, the next destination starts with the next row or the column section if rows have yet to begin. A partial read or automatic rollover can put the starting offset inside XML or a UTF-8 character. Raw fragments can change length when serialized, so a window that contains them has no exact starting offset. Use an early attachment for a complete document. Reading the window later leaves an existing subscription intact.

The [lifecycle tests](../test/worksheet-pipe.test.mjs) exercise separate copies, cancellation, stalled drains, slow final callbacks, malformed input, removal and sink errors. Attached copies get independent buffers up to 64 KiB. The archive waits for drain and finish. A failed destination rejects commit and aborts remaining output. Partial files can remain on disk. Removing a sheet detaches its destinations without ending them.

## Declared and available methods

The [method inventory](API-GAPS.md#declared-methods-on-live-instances) compares both implementations against the declarations that TypeScript callers see. ExcelJS declares a streaming worksheet as a Worksheet. Its writer lacks 18 of the declared methods, including addRows, spliceRows, getImages and getTables. Check the lifecycle restrictions before using an ExcelTS method after a commit.

The [reader comparison](../test/compare-reader-surface.mjs) checks all eight inherited workbook methods before and after consuming two populated rows. ExcelJS exposes none of them on the streaming reader. In ExcelTS the inherited worksheet collection is separate from the streamed sheets. Calling getWorksheet with the uploaded sheet name returns undefined. Use the worksheet reader yielded by the iterator. Read its columns and dimensions as properties. Both readers report the same bounds. ExcelJS returned default widths and visibility in this example. ExcelTS retained the first column's width of 19 and the hidden second column.

## The browser

`new stream.xlsx.WorkbookWriter({ stream })` takes a web `WritableStream` in the browser and in Node. The writer waits for `writer.ready` of the destination, as it waits for `drain` of a Node stream. Commit resolves after the stream has closed. `abort`, an abort signal and a failed export abort the stream with the reason. A locked stream throws a `TypeError` in the constructor. `writer.stream` is then a small Node-like sink over your stream.

Rows that the destination has not taken wait in Blobs, one for each 64 KiB of XML. A producer that never yields fills them, as it fills temporary files in Node. Yield between batches, for example by awaiting the next page of data. A corked `sheet.stream` keeps its observed XML in memory.

The browser needs a `stream`. A `filename` and the memory output throw a `TypeError`. `sheet.stream.pipe()`, `writer.zip.pipe()` and the worksheet XML pipes need Node. Only the zip `level` and `store` settings work, and other zlib settings fail the export. `sheet.stream.write` takes bytes or UTF-8 text. Web workers are untested.

Compression uses fflate, which the writer already uses in Node. In Chromium 159, fflate at the default level 1 took 405 ms for 26 MB of worksheet XML and `CompressionStream` took 288 ms. `CompressionStream` has no level setting.

One million rows of six cells were written to a `WritableStream` and read back from a Blob in headless Chromium 159. The live JavaScript heap, measured after forced garbage collection, stayed at 8 MB or less for 100,000 and for 1,000,000 rows. Without forced collection the used heap, garbage included, peaked at 146 MB. Writing took 25 seconds and reading 46 seconds on a shared 4 core machine. The file was 37 MB. openpyxl opened a smaller file from the same script and matched every value. The [web writer tests](../test/web-writer.test.mjs) run both platforms. Other browsers are untested.

## Reader

`stream.xlsx.WorkbookReader` also takes a `Blob` or `File` and a web `ReadableStream`, in the browser and in Node. A Blob is read in place, so nothing is copied and Node writes no temporary file. The browser gathers every other input into a Blob before the first sheet, one megabyte at a time. Browsers keep large blobs outside the JavaScript heap. A file path needs Node. In the browser, the reader events come from a small emitter of its own with the order and errors of Node. The worksheet XML pipes and `sheet.stream.pipe()` need Node. The [web reader tests](../test/web-reader.test.mjs) run both platforms.

The rest of this section describes a file path or async byte source on Node.

The Node reader stages the complete compressed file or async byte source in a private file. The first row is available after input EOF, directory checks and required metadata. Worksheet and shared-string XML pass through an incremental decoder in chunks of at most 4,096 bytes. Pulling the next batch lets decompression continue. The XML decoder discards complete rows and keeps shared formula sources separately. [Input budgets](READER.md) apply to compressed bytes, declared and observed expansion, XML, cells, shared strings and time. The time limit does not count the time in which the caller holds a sheet or row. Stalled input waits observe abort and timeout. An input iterator under user control may ignore its return request.

Before iteration, `reader.stream` and `reader.workbookRels` are undefined. During a read, stream identifies the supplied iterable or the file stream opened for that read. The reference survives completion and can point to a closed stream. The next read replaces it and clears earlier relationships. When the reader reaches the workbook relationship part in ZIP order, `workbookRels` lists each original Id, Type, Target and any explicit TargetMode in file order. These records and their array are read-only.

[Sheet delivery](../test/compare-reader-order.mjs) depends on ZIP order. A sheet encountered before either the shared string cache or workbook relationships is queued for the end of the archive. A later sheet can arrive first. Deferred sheets retain their relative order. With shared strings set to emit or ignore, all sheets are deferred. This also controls the order of worksheet entry events when row delivery is disabled. `WorkbookReader.Options` lists the choices in ExcelJS order. ExcelTS freezes the lists because validation uses them.

An archive worksheet exposes `iterator`, the async iterable of XML bytes used by the row parser. Consuming the source directly advances that same input. The [reader field comparison](../test/compare-reader-fields.mjs) covers both writers and readers.

For standalone XML, the [direct constructor](../test/compare-worksheet-input.mjs) accepts `entry` or `iterator`. Pass an async iterable of text, bytes or both, or a readable legacy Node Stream. The public iterator retains the supplied object's identity and inferred type. Reading a legacy stream starts on the first request for data. A pre-aborted read leaves the stream unopened. The same [XML input limits](READER.md) apply to each direct input. [Lifecycle tests](../test/worksheet-input.test.mjs) cover early loop termination, premature closure, cancellation between rows in one batch, timeouts and source errors.

Use nested async loops for backpressure. Breaking either loop closes that iterator. Explicitly close any iterator you drive manually with `return()`. [Sheets can be read after the loop](#sheets-read-after-the-loop). A row can be delivered before later XML, CRC, cancellation or budget errors. Stage side effects separately if all-or-nothing processing matters. Ignored and skipped parts are not fully decoded or checksum-verified.

### Sheets read after the loop

A sheet from `for await (const sheet of reader)` stays readable when the loop moves on, ends or is left with `break`. Programs can pick a sheet by name and read it afterwards, or collect the sheets first. Several sheets can be read in any order and at the same time. The [paired comparison](../test/compare-late-sheets.mjs) checks these programs with the usual ZIP order, in which sheets precede the shared strings. ExcelJS copies each of these sheets to a temporary file. With the other order its unread sheets hang once the loop moves on. ExcelTS opens every sheet from the one staged input, so the order of the parts has no effect.

A sheet can be read once. A second read throws `Worksheet stream is no longer available`, where ExcelJS returns no rows. A read that has begun continues after the loop moves on. All sheets of a read share its [limits](READER.md), including late reads. The time limit counts reading only, not the time in between.

The staged input is one private file for each read. It is removed

- at the end of the loop, if every sheet that the loop handed out was read or its rows loop was left;
- otherwise when the last of these sheets has been read;
- when nobody reads for as long as the time limit (`limits.timeoutMs`, 5 minutes by default) after the loop. Later reads fail with `LIMIT` and `timeoutMs`;
- when the `signal` of the reader aborts. Later reads fail with `ABORTED`;
- when the garbage collector finds that the program dropped the remaining sheets, or the loop itself;
- when the process exits, also through `process.exit()` or an uncaught error. A crash or a kill signal can leave the file behind.

A skipped sheet counts as unread, because the reader cannot know that its caller will not come back. A server that skips sheets of large files can abort the signal when it is done, which frees the disk space at once. No file handle stays open between late reads and nothing here keeps the process alive. ExcelJS removes the copy of a sheet when the loop moves on, leaves the copies after a `break` until the process exits and never closes the handles of skipped sheets. The [late sheet tests](../test/late-sheets.test.mjs) cover each case.

### Standalone worksheets and events

A [standalone worksheet](../test/compare-worksheet-modes.mjs) snapshots selection at the start of parsing. The runtime constructor's `iterator` spelling requires `worksheets: 'emit'` to request rows. ExcelTS keeps its default row output for the declared `entry` spelling. Either spelling accepts explicit `ignore`. Omit both outputs to leave the input unopened. A call to `read()` still emits `finished`. In link-only mode, the XML reader skips values, styles and row dimensions while counting declared columns, rows, cells and hyperlinks against their limits. With `hyperlinks: 'cache'`, the lookup is created when parsing starts. With `hyperlinks: 'emit'`, links are available through `parse()` and events. Async row iteration can populate a cache but never yields hyperlinks as rows. A WorkbookReader with `worksheets: 'ignore'` continues to skip worksheet parts.

A [rectangular hyperlink](../test/compare-worksheet-link-ranges.mjs) produces one record with the original `ref` and relationship ID or internal location. In cache mode use the whole reference, for example `sheet.hyperlinks?.['A1:B2']`. A range counts as a single relationship and leaves row and column extents unchanged. The reader skips records with reversed ranges, sheet qualifiers, multiple areas or out-of-grid endpoints.

[Direct worksheet shared strings](../test/compare-worksheet-strings.mjs) depend on the supplied owner. A plain Workbook has no cache, so cells of type `s` retain a `sharedString` index. With a previously populated WorkbookReader, the parser looks up each referenced string or rich value in its cache. Choose the matching workbook, since indices are local to the file. Select `sharedStrings` on the outer reader when deciding whether to build that cache. A standalone worksheet cannot load a separate string table. A missing entry in an existing cache fails with `DATA`.

For [direct worksheet styles](../test/compare-worksheet-styles.mjs), use a WorkbookReader that has already read the same file with `styles: 'cache'`. The owning reader's style selection takes precedence over the direct sheet option. This includes row styles and date conversion in both the 1900 and 1904 calendars. You can use `worksheets: 'ignore'` on the owner to collect the style table without decoding its rows. Start reading the standalone sheet before reusing the owner for another workbook. With a plain Workbook, styled values stay numeric by default and explicit cache mode rejects unknown style IDs.

`read()` emits worksheet readers, row events on each sheet, a sheet finished event, then workbook end and finished events. Register listeners before reading. A `worksheet` listener may read or iterate its sheet itself. The workbook read then waits until it finishes, so close an iterator that stops early with `return()`. The time limit and signal still end a read whose listener abandons its sheet. Error listeners handle failures. Without a listener the promise rejects. Use `entries: 'emit'` to observe entry types. `parse()` yields worksheet and hyperlink reader records. With `sharedStrings: 'emit'`, `parse()` yields individual `{ index, text }` records. ExcelTS adds non-enumerable `eventType` and `value` fields so the README switch also works. Spreading and JSON serialization preserve the ExcelJS 4.4.0 shape. The `value` is an index/text pair, with text either a string or a rich text object. In this mode `read()` emits a `shared-strings` callback per table entry before the indexed rows. ExcelJS skips these callbacks. Emit and ignore modes leave `{ sharedString: index }` values in cells. Resolve these before document export. Cached strings and styles, hyperlink caches, shared formulas, column definitions, package metadata and a single wide row all affect peak memory.

With `hyperlinks: 'emit'`, the workbook's `hyperlinks` event and the corresponding parse record expose a [relationship reader](../test/compare-hyperlink-reader.mjs). Its `id` identifies the sheet part, `workbook` points to the reader and `options` describes that parse. By default the two readers share the same options object. Per-call overrides leave ExcelTS constructor settings unchanged.

Register a `hyperlink` listener and await the handle's `read()`, or iterate `handle.iterator` to get the original relationship XML, which may include comments and other relationships. Reading either way consumes the source. Repeating `read()` emits only `finished`. For portability start consumption inside the workbook callback or before advancing `parse()`. ExcelJS drains the entry when advancing. ExcelTS retains the XML until consumed or released, so avoid collecting handles for a large workbook. Its `count` and `each()` remain usable. In ExcelJS emit mode the count stays zero and `each()` throws.

Hyperlink emit mode separates sheet references from relationship targets. Cache mode exposes references by address. Relationship events use the Hyperlink enum value. ExcelJS labels these as Styles. The reader exposes dimensions and columns as getters as observed at runtime, despite callable upstream declarations. Workbook, worksheet and hyperlink readers expose Node listener registration, prepend, removal, introspection, limits and custom events. A regular callback receives its public reader as `this`. Completion events have no arguments. Each reader delegates to its own Node emitter, so `reader instanceof EventEmitter` is false. Stream iteration reads rows and column metadata and does not reconstruct a document with tables, images, merges and notes. Use document import for editing.

The [Node event comparison](../test/compare-reader-events.mjs) checks `getMaxListeners`, `setMaxListeners`, `getEventListeners`, `listenerCount`, `once` and `on`. Set a limit on each handle separately or pass several to `setMaxListeners`. Zero disables limit warnings. Use Node's `once` helper for a promise and close an `on` iterator when you stop consuming events. The event iterator can queue rows in memory. Prefer direct worksheet iteration for pull-based row delivery.

The reader inherits the Node capture-rejection setting in effect when constructed. ExcelTS leaves that global setting alone. With capture enabled, an async listener rejection reaches the public reader's `captureRejectionSymbol` method if present. Otherwise Node emits the monitored error event. Install an error listener even when using `errorMonitor`. The monitor alone does not handle the error. Event emission does not await async listener completion.

With `worksheets: 'ignore'` and deferred sheets, ExcelJS 4.4.0 on Node 24.22.3 produced an unhandled `ENOENT` for a temporary file after the reader completed. Its reader opens a temporary stream for a sheet that the caller cannot consume, then initiates file cleanup. The [ordering comparison](../test/compare-reader-order.mjs) tests ignored sheets with all dependencies ready on both libraries. The 20 ignored, deferred cases run only in ExcelTS. ExcelTS keeps no per-sheet temporary files.

### Reader workbook metadata

`reader.model` starts undefined. Without a document assignment it remains undefined during the workbook entry callback. The metadata becomes available immediately afterwards in ZIP order and stays available through completion, including when worksheets are ignored. A worksheet can arrive before that entry. Use the model after a successful read when you need the complete tab list. A new parse clears the previous metadata before reading the input.

The parsed metadata has the shape returned by `xlsx.parseWorkbook`. Its sheets describe tab order, IDs, names, optional state and relationship IDs. A missing state means visible. Views and defined names can be absent. The properties record can omit date1904. Calculation properties are an empty record. These are raw workbook records. Read cells from the async worksheet iterator. See the [32 comparisons](../test/compare-reader-model.mjs), [lifecycle tests](../test/reader-model.test.mjs) and [XlsxWriter fixture](../test/reader-input.py).

[Document assignments](../test/compare-reader-model-inputs.mjs) are visible before reading, during the workbook entry callback and after an explicit assignment at completion. ExcelJS retains the original object. ExcelTS validates and stores a detached document, which costs memory proportional to that document. If reading fails before the workbook entry, the assigned document stays available. Set `reader.model = undefined` to release it. Assignments cannot redirect subsequent worksheets or alter parsing.

The getter returns `WorkbookPart | WorkbookModel | undefined`. Save the snapshot locally and test `model && 'worksheets' in model` for a manually assigned document. Only the parsed metadata provides sheet relationship IDs. Load the file into a document Workbook to keep its rows after reading.

### Intermittent ExcelJS reader failure

On Node 22.13.0 one [ordering comparison](../test/compare-reader-order.mjs) stopped after the first worksheet with no styles entry or second sheet visible. The input placed workbook relationships late and cached shared strings. A separate 200-run reference-only test lost the styles entry and second sheet once at iteration 137 with early relationships and shared strings ignored. The exact trigger is unknown. Keep the complete event assertions enabled. To repeat the reference-only test from the repository root, set `prefix` to the isolated ExcelJS installation and run the following on Node 22.

```sh
node --input-type=module - "$prefix" --reference <<'JS'
for (let n = 1; n <= 200; n++) {
  try {
    await import('./test/compare-reader-order.mjs?trial=' + n);
  } catch (error) {
    console.error('Trial', n, error);
    process.exitCode = 1;
  }
}
JS
```

On Node 24.22.3, the [dimension model comparison](../test/compare-range-model.mjs) intermittently stopped in the ExcelJS 4.4.0 streaming reader at `workbook-reader.js:303` with `this.model` undefined. The complete comparison passed on a fresh run. A separate stress run reproduced the exception on iteration 25 of the paired check and iteration 59 using only the ExcelJS writer and reader. The exact iteration varies and a clean run is possible. The same stack appeared in a Node 26 reader-fields comparison and during the [reader examples](../test/compare-reader-examples.mjs) on Node 22.13.0. This does not explain a separate intermittent style-cache assertion. Keep both checks enabled.

The same exception occurred in the [reader surface comparison](../test/compare-reader-surface.mjs) on Node 24.22.3. The dimension, reader example, surface and [field](../test/compare-reader-fields.mjs) comparisons now place workbook metadata before worksheet entries for the ExcelJS streaming reader. The [runtime inventory sample](../test/runtime-samples.mjs) also uses metadata first for both implementations after a Node 24 failure at the same line. It asserts that the streaming reader exposes the intended worksheet before recording its methods. The [fixture helper](../test/reader-fixture.mjs) preserves the contents of every member. ExcelTS reads both entry orders. This isolates the reference timing issue from the API comparisons and leaves production package ordering unchanged.

After [installing the isolated reference](../CONTRIBUTING.md#local-verification), set `prefix` to its directory and run this from the repository root. Each import reruns the test in one Node process. The reference-only mode skips loading ExcelTS.

```sh
node --input-type=module - "$prefix" --reference <<'JS'
for (let i = 0; i < 100; i++) {
  await import('./test/compare-range-model.mjs?iteration=' + i);
}
JS
```

## Acceptance

Test sparse and interleaved sheets, commits, lifetime errors, abort, compressed and stored output, file and stream targets, slow and failed sinks, optional styles and shared strings, notes, links and formulas. Include ExcelJS and openpyxl readback, declarations, packed Node 22/24/26 and browser isolation. Publish measured resource use with commands and environment. Keep remaining gaps in FEATURES.md and the handoff.

The [built-in format comparison](../test/compare-builtin-formats.mjs) also exercises a workbook with a shared string in B1 and format 0 in A1. With workbook relationships and shared strings before the sheet and styles after it, the ExcelJS 4.4.0 streaming reader on Node 26 returned undefined for A1's format. Both document readers and the ExcelTS stream retained it. The comparison now puts metadata first for the reference stream only, keeps the original bytes for all other transfers and separately checks the late styles part on ExcelTS.
