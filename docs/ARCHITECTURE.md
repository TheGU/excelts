# Architecture and decisions

## Reference behavior

ExcelJS 4.4.0 is the compatibility baseline. Its public examples, declaration file and observed behavior inform our tests. Write new TypeScript from those requirements. Its internals are free to change independently of ours. If incorporating upstream code or tests, review the license and preserve all required notices. Keep a record of the source and revision.

## Module boundaries

| Directory                         | Responsibility                                                 | Dependency rule                                                                 |
| --------------------------------- | -------------------------------------------------------------- | ------------------------------------------------------------------------------- |
| `src/index.ts`, `src/workbook.ts` | Public exports, workbook ownership and coordination            | Connect model, codecs and platform adapters here                                |
| `src/core/`                       | Values, bounds, addresses, sparse rows and sheets              | No ZIP, XML, filesystem or environment imports                                  |
| `src/xlsx/`                       | OOXML parts, relationships, text escaping and archive creation | Read the model through its public surface. Keep export state local to one write |
| `src/platform/`                   | Environment-specific I/O                                       | Receive bytes. Keep workbook semantics outside this layer                       |

The public `Workbook` owns the ordered sheets and exposes the familiar `xlsx` methods. Keep source types authoritative and generate declarations. Export types for child objects so consumers obtain valid instances through the workbook. Add interfaces at real boundaries when multiple implementations need them.

## Initial decisions

- **One package and one ESM build.** Modern Node can also load it with `require`. This preserves a single identity for classes across import styles. A conditional package import selects file I/O. The two classic browser scripts bundle this entry with the browser file adapter.
- **Strict TypeScript, npm lockfile, tsc, Node test runner, Prettier.** Use the same compiler output for Node and browsers. Keep bundling out of the runtime dependencies.
- **One-based coordinates and sparse maps.** Stable cell identity and ordered iteration matter. Sort allocated rows and cells during traversal. Measure this cost before introducing indices or caches. Validate bounds before allocating and validate row inputs before attachment.
- **Shared strings per export.** ExcelJS 4.4.0 loses an empty inline string on read. Shared strings keep empty text distinct from missing cells and deduplicate repeated text. Unique strings consume memory. The streaming writer defaults to inline text.
- **ZIP output.** Use fflate for ZIP output. Keep XML construction small and specific to the supported types, with centralized escaping. Never use the writer as an input parser. Only fixed names and internal numeric IDs determine archive paths.
- **Buffered first.** The promise-based API preserves familiar call sites. XML generation and compression run synchronously and retain the archive in memory. The Node writer has a separate commit lifecycle.

## Worksheet mutations · 2026-12-14

ExcelJS 4.4.0 distinguishes tab order from numeric identity. The workbook keeps a map keyed by numeric ID and sorts a copy by orderNo and ID for tab traversal. This supports ID reuse and direct changes to tab positions. Default lookup uses the lowest ID. On model restoration a separate index maps each sheet ID to its first position in the tab descriptors, so the body array can arrive in any order. Print definitions refer to tab positions in the exported list. Column handles own their validated widths so resizing never reapplies headers. Assigning the full column list replaces the handles. Row objects keep a shared key lookup across that change.

[Column keys](../src/core/grid-map.ts) keep their numeric targets in a Map. A read-only array of names follows JavaScript property order, including the array index boundary. The array is shared across keyed row inputs and callback walks until a key is added or removed. Each visit resolves the current target. Nested walks can see new names without changing the outer traversal. Creating own properties with Object.fromEntries keeps special keys such as `__proto__` safe. Input records still require own values.

Replacing `row.values` validates a detached row first, then swaps its cell map. ExcelJS also detaches old cells. This trades temporary memory during replacement for atomic validation. The [sparse grid map](../src/core/grid-map.ts) merges sorted initial keys, lazy follower spans and keys added by callbacks. Each active walk queues only new positions ahead of it within its original bounds. Nested callbacks forward additions to outer walks and restore tracking in a finally block. No queue or sorted index persists after the walk. Explicit `includeEmpty` snapshots the last coordinate and materializes gaps to match ExcelJS.

## Formatting and expressions · 2026-12-14

A cell starts with a frozen style snapshot. Accessing `cell.style` creates an editable view on demand. Its six setters validate a replacement field before installing a new snapshot. Direct whole-style assignment validates the supplied record and keeps its identity. External additions, deletions and edits are visible on the next access. Model creation and serialization validate the current values again. Internal snapshots from a row copy or model transfer remain detached.

Each shared merge keeps the editor present at the start of the merge. A replacement detaches only the target. Followers created later still use the original editor without allocating an entire merged rectangle. Direct links also preserve a replacement's independent formatting across model transfer.

Document import creates an editor for each cell format index. Cells and axes with an explicit nonzero index reuse it across worksheets. Each nonzero font, fill or border index also has a workbook-local slot shared by the editors that reference it. Views and mutable nested values are created on demand. A snapshot checks the slots for edits even when the caller never accessed that cell. Replacing a field breaks its link only after validation succeeds. This avoids copying a large gradient for each cell. The streaming reader continues to supply frozen source records so an edit on one emitted row cannot change the interpretation of future rows.

The documented Styles and Fonts examples rely on changing caller objects after assignment. Direct setters for font, fill, border, protection and alignment keep those references alongside the validated record. Reading a field from a frozen record creates an editable copy on first access. Cells inherit the applicable row and column references, with row values taking priority. The editor validates live values together when producing an immutable record for a model, inheritance, row commit or export. This costs extra validation for live fields and keeps committed rows independent of later edits. Plain cells and untouched internal snapshots need no editor at export. The public style view stays lazy even after direct field assignment.

Rows and columns use the same [field editor](../src/core/field-editor.ts) as cells. Writing through a style object updates only the owning default. A property setter on the row or column also visits existing cells. Internal inheritance, model generation and serialization use immutable snapshots, so reading a row's formatting during export avoids allocating an editor. The default workbook font alone supplies Calibri at size 11. Other font records include just the supplied properties.

Formula and hyperlink getters make fresh copies so edits pass through assignment validation. Direct and cached errors retain the original assigned object. A weak map associates each validated error record with that live object, or creates an editable copy on first read for imports. Bulk assignments preserve the same identity through staging. Capture checks the current code and emits a detached record. Model transfers and later edits cannot change a committed row. Cached dates retain the same isolation as ordinary dates.

Each rich text cell stores a validated record. A weak map associates that record with the original assigned object or an editable copy created on first access after import. Cells referencing one shared string use the same record. Each inline string has its own record. Model, CSV and XLSX capture validate the live runs and build fresh immutable records. This keeps committed rows and shared string registries stable while later edits remain visible in the grid. Both the validated record and the editable value may occupy memory until the last cell releases the record.

A rich note retains the caller's object. Sharing it between cells also shares text runs, fonts, margins and protection. Assignment validates the initial content. Model capture, grid movement and serialization validate the current state. Capture each setting once and use the same validated snapshot for the comment and VML drawing. This keeps late mutations out of committed streaming rows. XLSX import and model restoration create independent editable objects because files and models do not preserve the original sharing relationships.

The XLSX writer builds fresh font, fill, format and shared-string tables per export. Canonically ordered XML records serve as deduplication keys. The codec traverses allocated entries so styled blanks and custom row heights survive even though public iteration normally skips empty data.

Use UTC milliseconds for dates. ExcelJS 4.4.0 encodes February 28, 1900 as serial 60. Excel reserves that number for a fictitious leap day. The writer maps real dates to serial 59 or 61 at the boundary and lets callers supply 60 explicitly as a number.

Grid splices move frozen style records or existing editors directly with their allocated cells and axes. This keeps edits through retained style references visible and avoids creating editors for unobserved cells. A validation set belongs to one staged operation and checks each distinct live editor once. Later edits start a fresh set because callers can mutate a nested field between splices. Inheriting formatting for a newly inserted row still takes an independent snapshot.

The worksheet checks a splice against the coordinates it can actually change. For equal counts this is the closed interval being replaced. For any size change it extends from the first edited position to the end of the axis. Row-local edits further restrict the check to one row. Keep merge, table, linked cell and grouped formula checks on this same interval. A column replacement retains later definitions and their handles. The check inspects only formula values so it does not create editable copies of unrelated rich strings.

When inserting rows above a merge, the worksheet stages the relocated rows and inserted values against an empty merge map. A write into the former rectangle could otherwise change a live master even if a later row fails validation. The worksheet shifts each complete range, checks its bottom boundary and reconnects only allocated followers. Cells keep their shared and detached style handles. On success all rows use the same live registry again, so subsequent merges and unmerges reach both old and new rows.

Merged rectangles store one anchor each. Cells link to it on demand. This prevents a large empty merge from materializing the whole grid. Lookup currently scans merge ranges on creation. Measure this cost before adding an interval index. Row duplication collects the source row and cell style editors once. Temporary cells supply the effective styles of implicit followers without allocating source rows or filling gaps. Each distinct editor is validated before moving defined names. All copies attach those editors, retaining shared edits until a whole style is replaced. Formatting inheritance for inserted and appended rows still uses snapshots.

Only explicit expression objects create formulas or external links. Links are worksheet-local relationships. Formula results are caller-supplied caches, with recalculation requested from the consuming application. Never evaluate expressions in the library. Preserve this boundary when reading untrusted workbooks.

## XLSX input · 2026-12-14

The reader loads lazily, snapshots input and builds a detached sheet map. Workbook ownership changes once, after validation and a final cancellation check. ZIP validation uses the native zip.js core and XML events use sax. [Adapter experiments](READER.md) record candidate versions, measured costs and tradeoffs. Both dependency families need continued review on upgrades. The reader retains expanded parts during import but releases completed row and shared-string XML subtrees. Promise-based file and byte stream methods use the same bounded document codec. The separate streaming reader owns its input until iteration ends.

## CSV input and output

CSV export and whole-sheet snapshots share a single ordered walk of merge ranges and allocated rows. A snapshot keeps allocated blank rows. CSV decides how to handle blank records and supplies its own repeated byte check. Individual row and column snapshots visit only their axis and reuse the same value copying routine. Only ranges that intersect the current row contribute values to its temporary array. This preserves sparsity and lets a mapper distinguish untouched fields from blank merged followers. A follower count and repeated byte check reject large expansions up front. Counting through the last affected field on each row also bounds delimiter work for narrow ranges near column XFD. These checks apply before custom formatting and cannot bound the output of caller code.

Capture each CSV mapper once. Map over the completed input record or a zero-based snapshot of one worksheet row. Native array mapping preserves sparse fields and lets callbacks change pending positions without extending the traversal. On import, count fields before mapping and check for cancellation after each callback.

CSV and XLSX share source iteration and cleanup in `src/platform/streams.ts`. CSV waits on the caller’s abort signal and preserves its reason. XLSX applies its own deadline and error types. A pending iterator can ignore a return request, so cleanup initiates cancellation without waiting for arbitrary user code. File reads open the input after validating parser options, preserving access to the actual stream for cancellation.

The CSV parser maintains field, quote, escape, and line-ending state across decoded chunks. It builds a detached worksheet and commits through workbook ownership checks. This avoids pulling Node stream dependencies into the browser bundle and keeps fields, input bytes and cancellation under local control. The tradeoff is maintaining dialect and date compatibility ourselves. Keep reference comparisons with ExcelJS and independent Python csv tests. Evaluate using a maintained dependency again if parser maintenance or gap closure outweighs the bundle and runtime costs.

## Evolving the design

When a change affects multiple modules or the public contract, add a short dated decision here. Include the use case, evidence, alternatives, chosen tradeoff and a way to revisit it. Use [the roadmap](ROADMAP.md) for scope and [the handoff](HANDOFF.md) for current work.

## Editable dimensions and stored rectangles

Each editable extent owns its current immutable rectangle and optional sheet name. Create the live model only on demand. Validated edits replace the rectangle within that extent. Decoding or assigning a model starts a new extent so retained views cannot edit the replacement. A worksheet computes a new extent from its grid on each access. A streaming reader expands a single extent as it parses rows.

Worksheet dimensions count the blank followers of a merge even when the corresponding cells are unallocated. An unused master alone contributes no position. On export, the XML dimension includes the entire merged rectangle. A single-row or single-column range can therefore extend the XML dimension by one position at its start.

2026-12-20. Merged row and column counts use the union of follower intervals along each axis. Two disjoint rectangles can cover the same rows or columns. Counting each range separately overstates the totals, while expanding a full-sheet merge would require billions of cells. The worksheet builds intervals on demand and counts allocated positions outside them. Row queries scan the ranges. Default traversal combines sorted allocated coordinates with disjoint follower spans. It yields one position at a time so callbacks can stop early. Column callbacks share the worksheet walk. The worksheet checks the total uncommitted follower count before calling user code, since nested cell callbacks could otherwise expand an entire worksheet from a single merge. Revisit indexing if measured query times warrant the invalidation cost.

Worksheet dimensions return a fresh editable snapshot. Decoding or expanding that object replaces its immutable rectangle. The same bounds checks serve both the public API and the internal model. Merge keys, validations, tables and name registries retain immutable rectangles, so callers cannot change their coverage through a dimensions handle.

## Streaming output

Document export and streaming sheet commit validate live conditional formatting before assigning missing priorities. Each capture takes one immutable copy per rule and per shared style so a repeated rule consumes one priority. Discard the lookup after capture so the next export sees new edits. On import the XLSX reader creates one editable style per referenced differential format ID across the workbook. Separate loads have independent lookups.

Both writers use the same column XML serializer. The streaming writer calls it before the first row enters the spool, using that sheet’s opening default width and the workbook style registry. The saved XML can be empty. Finalization writes it alongside the final dimension without inspecting live columns again.

Sheet commit stages the captured groups with the row spool. Headers and footers have no relationship IDs or shared style dependencies, so the writer can validate and encode them at sheet commit. The final worksheet uses the saved XML even if another worksheet shares and edits the same input object. The XLSX codec allocates worksheet relationship IDs once, based on the parts actually being emitted. The writer publishes those IDs at workbook relationship staging or finalization, so staging an unrelated part does not expose them early.

The [page setup helpers](../src/core/page-setup.ts) separate creation defaults, sparse model copies and validated worksheet output. A direct assignment keeps its identity. Model snapshots copy supported settings and margins without filling in missing top-level fields. The worksheet codec captures print settings, headers, footers, conditional formats, filters, protection, validation rules and row breaks together. The streaming writer retains the selected background ID so the package writer can assign the relationship later. Validation dates use the same date system as the staged rows. A streaming sheet supplies the fit flag from creation. Only the workbook name serializer reads print areas and titles during export, since they can change after sheet commit.

The [Node writer](STREAMING.md) shares worksheet XML, cell typing and package relationships with document export. Separate per-sheet spools bound pending row data while allowing interleaved synchronous producers. This trades temporary disk space and synchronous local writes for lower peak memory. The archive stage awaits writable drain and streams each staged file through fflate. Version 0.8.4 omits the local data descriptor flag from the streamed central directory. Validate that generated layout and set the flag there. The encoder converts its timestamps through local Date fields. A UTC clock label inside a local daylight saving gap would shift during that conversion. Write the packed time into each generated file header and its directory record directly, retaining one number per entry. Keep strict ZIP checks for external inputs. Recheck the workaround on dependency upgrades.

The [archive observer](STREAMING.md#archive-observers) sits between ZIP generation and the Node sinks. The workbook owns part names and content. A private controller counts generated bytes and signals part completion after the final descriptor drains. Only listeners and secondary sinks need byte copies. Each attached sink uses the primary output adapter's failure and backpressure handling. Detaching a copy settles a pending drain without closing the caller's stream. This keeps the ordinary single-destination path free of extra archive buffers and avoids another ZIP dependency.

The writer uses fflate for ZIP records in every mode. Node's built-in raw DEFLATE transform supports the [extra zlib controls](STREAMING.md#node-compression-settings) that fflate cannot express. The conditional Node adapter computes the original byte count and CRC while feeding the transform. Its pipeline awaits each output write and observes the same cancellation signal. Only then can the ZIP writer finalize the entry descriptor. This adds no runtime dependency. Keep native compression out of the browser graph.

Streaming style lookups share the codec's cell format IDs. A streaming writer stores one frozen style snapshot per unique format. Document export skips that registry. Explicit differential registrations append distinct records as in ExcelJS. Automatic registrations reuse matching XML. Cached readers resolve zero-index components from the source tables when a caller requests a style. Row decoding keeps the existing sparse style representation, so adding an inspection API does not change cell inheritance.

Document export and prepared part assembly supply the generated Office theme when the model has no theme. This keeps the default out of the editable model and matches ExcelJS after a theme reset. ExcelJS otherwise imports an empty theme table from a theme-free file and can emit a relationship without a corresponding part on re-export. Package input still rejects missing targets.

Streaming writer startup encodes the generated Office theme and package relationships independently of the sheets. The package renderer reuses the staged bytes when the requested XML still matches. Checking the source XML keeps a later custom theme or clearThemes call authoritative. Only the public promise uses the configured provider. Internal setup and finalization use native promises. Streaming ZIP settings and the encoder share one validated snapshot so inspection cannot change compression halfway through an export.

The writer exposes read-only views over the same string table and comment registrations used to build the package. The table indexes plain text directly and rich runs by their serialized formatting. Separate maps prevent a literal XML string from colliding with formatted text. The row writer registers each sheet's first note after the spool accepts its row. Both the registry and the package writer derive the part names from the sheet ID.

## Streaming input

Reuse ZIP directory policy, expanded-byte accounting, relationship resolution, tab catalog, XML decoder and row parsing across document and streaming inputs. The Node streaming path stages compressed input for random access. It reads selected metadata into memory and connects worksheet and shared-string decompression to a pull-driven channel. This allows early termination and avoids retaining entire expanded worksheets. A row iterator cannot promise transactional import. See the [reader lifecycle](STREAMING.md#reader).

The streaming reader records the source opened by the input adapter, including the actual file stream used for paths. The package parser collects original relationship attributes only after target validation. These records are independent of the resolved paths used for loading. An immutable list becomes visible after catalog validation and is reset at the start of each parse. A sheet exposes its existing byte source so the parser and callers share one cursor without duplicating decompression.

### Reader events

The workbook and worksheet readers retain their document base classes. Worksheet handles are frozen. Store each Node EventEmitter separately in a weak map and bind listeners and rejection hooks to the public handle. Node 22, 24 and 26 read the listener limit directly from `_maxListeners` in the static helper. A non-enumerable prototype getter forwards this read without exposing mutable state or adding a TypeScript API. Recheck the [event comparison](../test/compare-reader-events.mjs) on Node upgrades. Native EventEmitter prototype identity remains a compatibility gap.

## Compatibility adapters

XLSX and CSV adapters expose their original owner through read-only, non-enumerable accessors. This avoids cycles when serializing a workbook. ModelContainer stays the owner across imports and exports even though each operation uses a temporary workbook.

Keep binary input portable and use conditional platform modules to return exact-length Node Buffer views or browser bytes. Adapt the public promise at API boundaries so internal async functions and global Promise remain unchanged. ModelContainer translates between a model reference and short-lived workbook instances, keeping document validation and serialization in one place. Compare actual Node exports separately from the static declaration surface.

## XLSX package assembly

The serializer emits each part with a group, fixed package path and XML or binary payload. Document writes encode these directly into the ZIP file map. Streaming writes attach staged rows between worksheet fragments. Low-level append helpers retain the groups in a weak map keyed by the detached model on its adapter. This keeps the same relationship IDs across interleaved exports and lets the model and rendered parts be collected together. Re-preparing replaces the snapshot. Standalone preparation trades memory for a consistent set of parts and does not expose writable codec objects or accept caller-provided ZIP paths.

## Browser scripts

The [browser build](../scripts/browser.mjs) packages the compiled ESM entry into readable and minified classic scripts for direct script tags. Both expose ExcelTS. The pinned esbuild development dependency replaces a separately installed CLI and handles bundling and minification together. A TypeScript-only build would still require visitors to resolve package imports and third-party modules. The cost is one platform-specific build binary and two additional files in the tarball. Offline builds need the matching optional esbuild binary in the npm cache. No install scripts are required.

Keep the dependency license texts in each file so a copied script retains its notices. Review these when the dependency graph changes. The browser target uses native Web APIs. The SAX parser handles the absence of its optional Node stream module. The workbook file adapter rejects operations that need Node. Keep the packaged scripts, a separately bundled consumer and the Node exports under test.

## Named matrix views · 2026-12-22

A workbook retains its DefinedNames handle across model assignments. Each assignment constructs a new registry before switching that handle to it. Retained matrices, templates, grid views and active walks continue using the registry they started with. A failed assignment leaves that registry installed. Repeated entries replace only the previous ranges and sheet membership for that name. XLSX import separately checks for overlapping definitions.

Track membership separately from occupied rectangles. This preserves the difference between an absent matrix and one whose final address was removed. A membership set holds worksheet identities so that renames follow the sheet and removal releases the reference. Registry enumeration reads names without allocating grids. Accessing a sheet key shares the sparse view used by findSheet. Empty registrations have no XLSX representation.

Name and sheet registration survive removal of the last address. Use that order for lookups, callbacks and serialization. An iterator fixes the list of sheets and captures the last occupied row on entering each sheet. It captures the last occupied column on entering each row. Replacing the list of immutable rectangles signals that callbacks changed membership. Rebuild the affected traversal from the next coordinate, skipping gaps between horizontal bands. Nested iterators own their cursors. This allows a callback to remove a full worksheet without walking its former cells.

Range reporting projects disjoint storage rectangles into vertical strips at their column boundaries. All columns in a strip have identical membership. Each strip exposes its current uninterrupted run of rows and advances only as the output consumes it. Choosing the earliest remaining row and then the leftmost strip reproduces vertical-first growth. Memory depends on rectangle boundaries. A heavily fragmented region can require quadratic work, while a single rectangle has a direct path. Reading the model leaves point records and live iterators untouched.

The named range registry owns coordinates. A sheet view is keyed by worksheet identity and a row view refers to a fixed row number. Array proxies resolve indices against current rectangles. Explicit helper calls retain empty rows without registering a name. Ordinary indexing creates row views on demand so reading the last row in a whole-column range does not allocate preceding rows. Weak maps identify views across matrices and prevent stale handles from writing into another worksheet with the same name. Ordinary addresses remain immutable. Templated points keep writable custom fields and read-only coordinates. [Matrix views](../src/core/matrix-view.ts) expose both row and column indices as virtual properties. Grid enumeration merges row intervals across rectangles and includes explicitly retained rows. Replacing a row snapshots and validates runs of consecutive addresses before removing the old entries, so self-assignment works. Views keep following their coordinate when its contents change. Row writes validate the address and delegate to the registry. Deletion and truncation subtract a point or a single rectangle. Enumerating a row visits only the column intervals on that row. Preventing extensions or defining a numeric property directly would break the proxy contract for future additions, so both views reject those operations.

[Template metadata](../src/core/matrix-template.ts) is separate from named rectangles. A weak map associates templates with matrices, then stores point records by worksheet identity and numeric coordinate. Creating a rectangle never expands its members into template copies. Point creation uses JSON copy semantics, with getters for the protected coordinates. Name replacement prepares all copies before changing membership. Splices move only metadata records after all affected rectangles pass bounds checks. The range model and file writers see only the coordinates.

## Unchanged table commits · 2026-12-22

Validate table result caches separately from the selected totals operation. A draft can hold a result before the formula exists. Share the scalar and error checks with cell formula caches and give the editable draft its own dates and error records. Only an active formula transfers a result to the worksheet.

A table can be edited through its setters, exposed arrays, column handles and mutable dates. A flag on the setters would miss edits. Commit validates a complete proposed layout and compares the normalized metadata and rows with the last committed layout before writing the grid. This costs a linear scan and a separate array of values for each row. Immutable cell records can be shared. The draft receives detached dates, including cached formula results. Explicit store and cacheState still request a grid write. See the [table comparison](../test/compare-table-commit.mjs).

A column style is a partial update. Capture its supplied fields once per proposed layout, including explicit clears, and validate them before writing the first cell. The [style patch](../src/core/style.ts) keeps both a frozen snapshot for metadata and the live component references for sharing with cells. Commit compares the keys and references. Nested changes have already reached the cells, so a commit can refresh the snapshot without overwriting direct worksheet edits. Replacing a component with an equal copy still installs the new reference.

## Workbook media

An image placement owns its anchors. Assigning a position copies the corner coordinates. The extent and hyperlink objects remain live. Model capture and drawing output use the same validation helper to read width, height, URL and tooltip once. This preserves class getters and prevents a second read from returning an unchecked value. Native coordinates are enumerable accessors on a frozen object with private mutable state. Each setter validates a complete candidate before replacing that state. A fractional edit computes its offset using the destination column or row size. The native model getter returns a detached copy. A worksheet model or drawing writer checks both corners together at capture time, allowing an application to move them in either order.

Keep image IDs separate from filenames. Each sheet references the workbook registration by zero-based ID. Both writers generate paths from the ID, a validated extension and the writer mode. Imported stems are descriptive metadata and never control ZIP destinations or filesystem reads. Model restore rejects filenames and inconsistent indices. Public lookups share the registration and its bytes. Registration copies the outer fields and records explicit file sources by object identity in a workbook-local weak set. Assigning a filename to a loaded image, an embedded registration or a new array entry cannot grant file access. Capture reads supported fields once, checks the source and metadata and copies the bytes before waiting for any file. This costs an extra copy for binary inputs during export and keeps asynchronous writes independent of subsequent edits. Public Media metadata accepts strings like the ExcelJS declaration. Only validated ImagePart records reach the XLSX writer.

## Table registration and column handles

One dictionary with a null prototype stores worksheet tables under their original registration keys. Expose a read-only view on demand. All mutations pass through worksheet registration and removal so a failed draft cannot replace a table or shadow inherited keys. A column handle keeps its original index and forwards field edits to a draft column by identity. Keeping the handle separate from the field prevents owner references from entering model snapshots.

## Editable worksheet views · 2026-12-22

A document worksheet keeps the supplied array so changes to display settings and panes remain visible through shared handles. [View normalization](../src/core/views.ts) validates a single reading of each record and computes missing frozen origins only for output. Model capture validates a detached copy and preserves the distinction between an omitted origin and an explicit scroll position. A restored sheet can therefore recalculate the default when its split changes.

[Worksheet property preparation](../src/core/properties.ts) reads supported fields once and separates the live settings from an immutable, validated copy. A streaming sheet saves that copy for its opening XML. This avoids reading getter-backed colors and outlines a second time. Document saves and model snapshots capture current values, and the reader gives the sheet its own editable tab color.

The [streaming worksheet](../src/stream/worksheet-stream.ts) keeps the validated opening snapshot separately. The spool assembles its header later, but ExcelJS fixes view settings when the worksheet is created. The streaming getter exposes the original array and shadows the document setter. This keeps later edits out of the file even before the first row commit.

## Named style declarations · 2026-12-22

Use the same mapped type for the [public style names](../src/api.ts) and [live style fields](../src/core/field-editor.ts). This lets named gradients, stop arrays, nested colors and cell getters support the edits already accepted by the runtime. Keep validation and internal records in style.ts immutable. Input positions accept read-only arrays, including table column options and cell or axis setters. As elsewhere in the style API, a supplied object retains its identity, including any restrictions imposed by the caller.
