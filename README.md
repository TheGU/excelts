# ExcelTS

ExcelTS is an early TypeScript implementation of common [ExcelJS](https://github.com/exceljs/exceljs) workflows. It reads, edits and creates a subset of formatted XLSX reports in memory. The package is private in `package.json` to prevent accidental publication. See [release readiness](https://github.com/TheGU/excelts/blob/main/docs/RELEASE-READINESS.md) for the current pilot scope and outstanding checks.

## Try it locally

Use Node.js 22.13+ and npm. From the repository root run `npm ci --ignore-scripts` and `npm run check`. Save the example as `example.mjs` in the root and run `node example.mjs`. It writes `users.xlsx` in the current directory.

```js
import ExcelTS from 'excelts';

const book = new ExcelTS.Workbook();
const sheet = book.addWorksheet('Users');
sheet.columns = [
  { header: 'ID', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 30 },
];
sheet.addRow({ id: 1, name: 'John' });
sheet.addRow([2, 'Lin']);
sheet.getCell('B3').value = 'Lin Chen';

await book.xlsx.writeFile('users.xlsx');
```

Use `sheet.getCell('B3')` or `sheet.getCell(3, 2)` to create or retrieve a cell. You can forward an optional column with a `number | string` row or address. A numeric row requires a column at runtime. A local range selects its first endpoint. For example, `sheet.getCell('C3:B2')` returns C3. Both endpoints must be valid. The two-coordinate form also accepts decimal strings, as do row arguments such as `sheet.getRow('2')`. In a worksheet coordinate pair, a decimal string from `'1'` to `'16384'` without leading zeros selects a column by number. If column D has key `'3'`, `sheet.getCell(2, '3')` selects C2 and `sheet.getRow(2).getCell('3')` selects D2. This corrects earlier ExcelTS builds that sent both writes to D2. Use the row method for a key or a numeric index for a position. `sheet.findCell('3', '2')` looks up B3 and returns `undefined` for an absent position.

The default import works as a type namespace in TypeScript, including `ExcelTS.Workbook`, `ExcelTS.Worksheet` and `ExcelTS.CellValue`. Named imports (`import { Workbook } from 'excelts'`) and modern Node `require('excelts')` use the same build. Use `await book.xlsx.writeBuffer()` for a Node Buffer or browser Uint8Array. The declared type fits `Blob`, `Response` and `Buffer.from`. Node Buffer slices share storage. Use `Uint8Array.from(bytes)` for an independent copy.

When migrating a Node application that used `exceljs/dist/es5` or `exceljs/dist/es5/index.js`, you can change the package name to `excelts` and keep the suffix. Both paths load the same modern code and TypeScript declarations as `excelts`. They require Node 22.13+ and provide no ES5 transpilation or polyfills.

The [runtime inventory](https://github.com/TheGU/excelts/blob/main/docs/RUNTIME-GAPS.md) covers APIs missing from the ExcelJS declarations. `new ExcelTS.ModelContainer(book.model)` provides XLSX operations on a plain model. The documented `ExcelTS.config.setValue('promise', Constructor)` selects a Promise implementation for public operations across this package instance. Use `Promise` to restore native promises. See [compatibility notes](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#runtime-exports-and-types).

You can pass a named TypeScript interface directly to `addRow`, `insertRow`, `addRows` and `insertRows`. It needs no string index signature. For example, `interface Item { readonly sku: string; qty?: number }` works with columns keyed by `sku` and `qty`. A batch can mix objects and positional arrays. Imported `Record<string, unknown>` values are checked as cells when their keys match configured columns.

For keyed rows and `sheet.eachColumnKey`, array index keys such as `'2'` and `'10'` come first in ascending order. Other keys such as `'02'` follow in registration order. If two keys refer to the same column, the last supplied value in that order wins. Reassigning a column's own key with `column.key = column.key` or `column.defn = column.defn` registers it again after other nonnumeric keys. Updating an alias with `setColumnKey` keeps its position. The callback receives a string key. Guard the column against `undefined` if an earlier callback can remove it.

Assigning `column.defn = { header: 'Amount', style }` keeps the supplied style object. Editing `style.font.italic` also changes cells that inherited that font. Changing `style.numFmt` affects new cells. Make these edits before committing the first row in a streaming worksheet.

Clearing `column.defn` with `null` or `undefined` keeps existing cells, column visibility and key lookups. It clears the declared key and column defaults. Object rows can still use the original key. To remove the lookup, call `sheet.deleteColumnKey(key)`.

ExcelTS preserves key aliases, deletions and rebindings through worksheet and workbook models. When the active keys differ from the column definitions, `model.columnKeys` contains the complete ordered list of `[key, columnNumber]` pairs. Delete this optional field to rebuild the keys from edited `model.cols`. Replacing `sheet.columns` also rebuilds the keys. ExcelJS 4.4.0 can retain keys pointing to old columns after replacement. XLSX stores the cell values only. Register keys again after loading a file.

A column definition with `children` is a header above several columns. ExcelTS merges the header cells.

```js
sheet.columns = [
  { header: 'Region', key: 'region', width: 14 },
  {
    header: '2026',
    children: [
      { header: 'Q1', key: 'q1' },
      { header: 'Q2', key: 'q2' },
    ],
  },
];
// Row 1: Region | 2026 (B1:C1). Row 2: Q1 | Q2. Region covers A1:A2.
sheet.addRow({ region: 'North', q1: 10, q2: 12 }); // row 3
```

Groups can hold groups. A group takes only `header` and `children`. An empty `children` list is ignored, as in ExcelJS. Set width, key and style on the child columns. A column whose header ends above the last header row is merged down to it. A column without a header leaves its cells empty. Afterwards `sheet.columns` is a flat list, and `header` holds all lines, such as `['2026', 'Q1']`. A list header without any group is not merged. ExcelTS rejects header cells that overlap other merged cells or a table merge. In a streaming worksheet, set the columns before the first row is committed. A loaded file has the merges as plain merged cells.

## Use a browser script

After `npm run build`, copy `dist/excelts.min.js` to your web server. Load it once as a classic script before your application code. The readable `dist/excelts.js` exposes the same `ExcelTS` global.

```html
<script src="./excelts.min.js"></script>
<script type="module">
  const book = new ExcelTS.Workbook();
  book.addWorksheet('Items').addRow(['Tea', 3]);
  const bytes = await book.xlsx.writeBuffer();
  console.log(bytes.byteLength);
</script>
```

Use a modern browser with Web Streams and native raw deflate decompression for XLSX input. Use a secure context for password protection and encrypted files. File paths require Node. [Streaming reads](#read-xlsx-rows) and [streaming writes](#write-a-large-xlsx-file) work in the browser too. These scripts include their license notices and ship without legacy polyfills. The alternate filenames `dist/excelts.bare.js` and `dist/excelts.bare.min.js` contain the same readable and minified code. Choose one script and use the `ExcelTS` global. Legacy ES5 browsers remain unsupported.

To locate a script in an installed package for copying or serving, use `require.resolve('excelts/dist/excelts.bare.min.js')` in CommonJS or `import.meta.resolve('excelts/dist/excelts.bare.min.js')` in ESM. All four scripts support CommonJS and anonymous AMD modules. For example, `const ExcelTS = require('excelts/dist/excelts.min.js')` loads a separate browser build. Use `require('excelts')` for Node file access and streaming workbooks. Each browser file has its own constructors and configuration.

For a TypeScript application using a classic script tag, add `/// <reference types="excelts/dist/excelts.js" />` to a script file to declare the `ExcelTS` global. Load the JavaScript separately in your HTML. Use the package root for ESM named imports.

## Current scope

| Area        | Behavior                                                                                                                                                                                                                                                                                                                                               |
| ----------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Workbook    | Add, rename, hide, remove and iterate sheets. Set document properties, window views and recalculation preferences. Look up by ID or exact name. Names are unique ignoring case. Names over 31 UTF-16 code units are truncated with a warning, and names that Excel cannot store are rejected.                                                          |
| Worksheet   | Edit column keys, widths, values and multi-row headers. Set visibility, outlines and row or column styles. Add one or many rows by object or array. Look up existing positions with `findCell` and `findRows`. Access row ranges with `getRows`. Get cells by A1 address or one-based row and column.                                                  |
| Values      | Strings, finite numbers, booleans, dates, rich text, errors, explicit formula and hyperlink objects, and null. Other records are stored as JSON text. Assigning `undefined` clears the cell to `null`. Empty text is distinct from a blank cell. Strings beginning with `=` stay text. Excel may round long numbers, so use text for long identifiers. |
| Sparse data | Arrays with a hole at index zero use one-based indexes. Rows return one-based sparse values. Iteration visits populated entries in coordinate order. Passing `{ includeEmpty: true }` fills gaps.                                                                                                                                                      |
| Output      | Buffered XLSX with shared strings and multiple sheets. Writing requires at least one sheet. XML generation and ZIP compression occupy the calling thread.                                                                                                                                                                                              |

See the [feature inventory](https://github.com/TheGU/excelts/blob/main/docs/FEATURES.md) for what neither library covers and what differs. Both packed scripts and a consumer-built bundle passed local VM and Chromium smoke tests. Other browsers remain untested. The built-in file adapter targets Node. Reader behavior can differ for control characters encoded with OOXML escapes.

See the [compatibility matrix](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md) for examples, differences from ExcelJS 4.4.0 and reproducible checks. [Benchmarks](https://github.com/TheGU/excelts/blob/main/docs/BENCHMARKS.md) cover both dense and sparse exports.

## Differences from ExcelJS 4.4.0

- Input without a workbook part fails with `PACKAGE`. ExcelJS returns an empty workbook.
- [Read limits](https://github.com/TheGU/excelts/blob/main/docs/READER.md#default-budgets) apply by default. They fit a sheet of full height with 20 columns in the streaming reader and 5 million cells in a document. Raise them through read options, or lower them for files from untrusted sources.
- Control characters in text survive with Excel's `_xHHHH_` escape. ExcelJS removes them.
- XML errors are reported by code, without the parser's text.
- Defined names with characters that Excel does not allow, such as hyphens or spaces, and names starting with `_xlnm.` are rejected on assignment.
- A defined name can precede its worksheet, but writing fails if that worksheet is still missing. ExcelJS writes the broken reference.
- One leading equals sign is removed from a formula, on assignment and on import, and from validation and conditional formulas when they are written. ExcelJS writes it to the file, where Excel has to repair it.
- Loose JavaScript settings follow ExcelJS: null means unset, and numeric strings and 0 or 1 are converted. A null flag of a data bar or icon set takes its default, where ExcelJS writes false. In style records the words `'true'` and `'false'` are flags, where ExcelJS takes both as true. Values that would produce a damaged file still throw, such as NaN in a cell, `#FF0000` as a color, a table name with a space or a column width above 255.
- Setting `font`, `fill`, `border`, `alignment`, `protection` or `numFmt` on a cell, row or column changes only that target, or its merge. ExcelJS also changes every other cell that shares the style, such as all cells with the same format after a load.
- Row edits through a merge, a shared formula or a table resize it as Excel does. ExcelJS leaves overlapping merges, stale table ranges or broken formulas. Array formulas and column edits through a table refuse a partial edit. A `fillFormula` over the first cell of a shared formula leaves the cells outside its range their former formula, where ExcelJS gives them the new one.
- Overlapping tables are refused, also when you assign `sheet.tables`. ExcelJS saves them.
- A streaming writer sends the ZIP while rows are committed, as ExcelJS does. The sheet being sent has no `<dimension>`, a failed export can leave a partial file, and a sheet cannot be removed once its rows are on their way. Sheets that wait their turn go to temporary files, while ExcelJS keeps them in memory.
- A streaming reader starts after it has received the whole file. ExcelJS starts earlier.
- A worksheet part or archive is limited to 4 GiB.
- Node.js 22.13 or a current browser is required. The `dist/es5` paths load the modern build.
- Writing a workbook without worksheets throws, as do row 0, a splice without a count and a conditional range with commas instead of spaces.
- `workbook.model` read before an unawaited `sheet.protect(password)` finishes does not include the protection. Writers wait for it.
- Links inside a workbook are saved the way Excel saves them, as a location. ExcelJS also adds an external target, and Excel then opens the wrong address. ExcelJS 4.4.0 cannot read the correct form and drops those links when it loads a file from ExcelTS.
- The part after `#` of an external link is kept on import, and a link on a range reaches each of its cells. A range of more than 1,000 cells, such as a whole column, reaches only cells that exist. ExcelJS loses both.
- When a file has two links on one cell, the first one is kept. ExcelJS keeps the last.
- An unknown conditional rule type and an auto filter record without `column` throw. ExcelJS leaves the rule or filter out of the file.
- Private fields such as `row._cells` do not exist.
- Six-digit colors gain an opaque alpha channel in the file.
- A validation `errorStyle` of `error` is written as the valid token `stop`. Other unknown words throw, and are dropped from a file.
- Options passed to the streaming reader's `read()` add to the [documented defaults](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader). ExcelJS replaces them.
- Picture corners given as addresses, such as `{ tl: 'B2', br: 'D5' }`, cover the same cells as `'B2:D5'`. ExcelJS starts the picture at C3.
- A two-cell picture anchor without `editAs` reads as `twoCell`, the file format default. ExcelJS reports `oneCell`.
- Fractional picture positions follow the real size of the cell, so `{ col: 0.5 }` is half a column. ExcelJS uses a scale that is too small for columns and rows with their own size.
- A picture with `ext` and an `editAs` of `absolute` or `twoCell` is saved between two corners, where Excel honors the setting. It loads with `br` instead of `ext`.
- Note shapes have distinct ids on every sheet. ExcelJS repeats them.
- Dates in Strict Open XML files load correctly and their notes are kept. ExcelJS misreads the dates and loses the notes. Both save Transitional files.
- A column with an explicit width of 9 keeps it beside `defaultColWidth`. ExcelJS drops it. A hidden, grouped or formatted column without a width takes `defaultColWidth`. ExcelJS writes 9.
- Conditional rules without a priority, or with 0, get the next free number. ExcelJS can write the same number twice.
- A table without rows covers one blank data row, as in Excel, and keeps `rows` empty. ExcelJS writes a table of headers only, which Excel repairs.
- Functions that are newer than Excel 2007, such as `IFS`, `XLOOKUP` and `LET`, are saved with the `_xlfn.` prefix that Excel expects. ExcelJS writes the bare name, which Excel shows as `#NAME?`. Loaded formulas keep the prefix.
- Spilling formulas from Excel 365 stay dynamic arrays. ExcelJS turns them into fixed `{=...}` arrays.
- Files with a sheet named `History` or with a sheet name of more than 31 characters open. A long name is cut to 31 characters, print settings and defined names follow, and formulas keep their text.
- Defined names for whole rows or columns, such as `Data!$A:$C`, are kept. ExcelJS loses them.
- Plain text ahead of formatted runs in one cell is kept. ExcelJS drops it.
- CSV import keeps fields of blanks, literals such as `0x1F` and integers of more than 15 digits that a number cannot hold as text. ExcelJS turns blanks into 0 and rounds long numbers.
- Sheet names that read as a number or a cell, such as `2024` or `Q1`, are quoted in references. ExcelJS writes them bare.
- Assigning the `id` of another sheet throws, and a workbook with a repeated table name fails when it is saved. ExcelJS writes both to the file.
- Cells with elapsed time formats such as `[h]` alone, or with `YYYY/DD`, load as dates. ExcelJS returns a number.
- A streaming reader returns formula results as the document reader does, with booleans and `sharedFormula`. ExcelJS returns 1 or 0 and an empty formula.
- `xlsx.write()` resolves without a value. ExcelJS returns the `xlsx` object.
- A failed CSV import leaves no worksheet. ExcelJS keeps a partly filled one.
- CSV export writes rich text as plain text and keeps every blank row before the first data row. ExcelJS writes JSON and one blank row fewer.
- January and February 1900 dates follow Excel's calendar. ExcelJS is [one day off](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#exceljs-compatibility) for those serials.
- Every [conditional rule type](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#conditional-formatting) of the file format loads and saves, and rule formats keep font flags that are switched off. ExcelJS drops both.
- Validations and conditional rules from Excel's extension block, such as lists on another sheet, load and are saved in the ordinary elements. ExcelJS drops them.
- Equal validations on adjacent cells are joined only if their formulas have no relative reference, and a rule keeps its meaning when its range is split. ExcelJS joins them, so they check other cells. A rule you type stays as typed in every cell. ExcelJS moves the same text along adjacent cells, so if you assign one rule with relative references in a loop, use `sheet.dataValidations.add('C2:C100', rule)` instead. A rule read from a cell moves with the cell when you assign it or a spread copy elsewhere, as a copy in Excel does. Its `formulae` still show the text for the cell it came from, as in ExcelJS, and text you change in place counts from that cell. A new `formulae` array counts from the cell that has the rule. If your own rule has relative references, a read returns a linked record rather than your object. Edits reach your rule, but `structuredClone` rejects the record. Copy it with `{ ...rule, formulae: [...rule.formulae] }`, which also ends the connection to the first cell.
- A typed list over 255 characters, a validation title over 32, and a validation message or link tip over 255 throw on assignment. Excel cannot open such texts without a repair. Loaded files keep theirs.
- Both writers add the hidden name `_xlnm._FilterDatabase` for a filtered sheet, as Excel does. LibreOffice needs it to show the filter.
- A data bar without lengths in a file reads as 10 and 90, the defaults of the format. ExcelJS reads 0 and 100.
- The default font, named cell styles, custom palette and quote prefixes of a file are kept. ExcelJS replaces the font with Calibri 11 and drops the rest.
- Cells with the East Asian date formats 27–36 and 50–58 load as dates. ExcelJS returns numbers.
- Column widths above 255, font sizes above 409 and zooms outside 10 to 400 in a file read as the nearest allowed value. ExcelJS keeps them.
- Text beside a formula in a file is its result. ExcelJS reads `NaN` there.
- A second read of a streamed sheet throws. ExcelJS returns no rows.
- Comments on cells that have no cell record are kept. ExcelJS drops them.
- [Charts, shapes and pivot tables](#charts-shapes-and-pivot-tables) of a loaded file are kept. ExcelJS drops them.
- `sheet.addPivotTable` [adds a pivot table](#add-a-pivot-table). ExcelJS 4.4.0 has no such method.

As in ExcelJS, [content the model cannot hold](https://github.com/TheGU/excelts/blob/main/docs/READER.md#preservation-and-errors), such as macros, form controls, slicers and chart sheets, is skipped on import without a warning. It is lost when the workbook is saved, so keep the original file.

## Read and edit a workbook

```js
const imported = new ExcelTS.Workbook();
await imported.xlsx.readFile('users.xlsx', { limits: { maxCells: 20000 } });
imported.getWorksheet('Users').getCell('B2').value = 'Johanna';
await imported.xlsx.writeFile('edited.xlsx');
```

`xlsx.load(bytes, options)` accepts a Uint8Array, Node Buffer or ArrayBuffer. As in ExcelJS, untyped code can also pass a Blob or File, a binary string, an array of byte values, or a promise of any of these. `xlsx.read(source, options)` consumes an async iterable of byte chunks. `xlsx.write(destination)` ends a Node writable and waits for completion. It also takes a web `WritableStream`, in every runtime, and resolves once that stream is closed. `csv.write` does the same. These methods buffer the entire file. Use `{ ignoreNodes: ['dataValidations', 'sheetViews'] }` to [skip worksheet sections](https://github.com/TheGU/excelts/blob/main/docs/READER.md#selective-worksheet-import) on every sheet. Read options accept an AbortSignal as `signal` and positive integer `limits`. Timeouts and cancellation also apply while waiting for the next input chunk. A failed read leaves the previous workbook intact. Parse errors expose `XlsxReadError.code` and the exceeded `limit` when applicable.

For a Base64 document, call `await workbook.xlsx.load(text, { base64: true })`. The same option accepts encoded bytes in `load`, byte chunks in `read` and a text file in `readFile`. Standard and URL-safe alphabets work with line breaks or omitted padding. Strip any data URI prefix first. The input limit (256 MiB by default) includes whitespace and padding. Malformed input fails with `ARCHIVE`. Writes still produce binary XLSX.

XLSX and CSV readers accept Uint8Array chunks created in another browser window or Node VM. For a subarray, only its visible bytes count toward the input limit. Pass a raw ArrayBuffer directly to `xlsx.load` or an image registration. Wrap it in `new Uint8Array(buffer)` before yielding it as a stream chunk.

For XLSX and CSV, use a Node `Readable` for input and a `Writable` for output. Existing wrappers typed with the base `Stream` can forward either operation. ExcelTS checks the actual stream direction at runtime. A read accepts an async iterator, a web stream reader or a legacy Node `Stream` with `readable === true` and `pipe()`. A legacy producer should implement `pause()` and `resume()` to respect backpressure. A write needs a writable destination with completion events. Supply a fresh destination for each successful write. ExcelTS rejects closed or destroyed Node streams and discards pending output if the stream fails during formatting.

The buffered methods `writeBuffer(options)`, `writeFile(path, options)` and `write(destination, options)` accept the same [write options](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#xlsx-write-options). For example, `await workbook.xlsx.writeBuffer({ useSharedStrings: false, zip: { compression: 'STORE' } })` writes inline text without compression.

Assign `sheet.name = undefined` to restore the default name, such as `sheet2` for worksheet ID 2. Moving a tab leaves its ID unchanged. A duplicate name leaves the previous name intact and throws. Document sheets now reject case-only changes such as `Data` to `DATA`, matching ExcelJS. Streaming sheets allow case changes and always write a valid name after a reset. For CSV input, omit `sheetName` or pass `undefined` to use the default. An explicit `null` is invalid.

Use an exact sheet name or numeric ID with `removeWorksheet`. Check a possibly missing selection first. In JavaScript, passing `undefined` or omitting the argument selects the lowest worksheet ID and can remove that sheet. Other unsupported selector types leave the workbook unchanged.

The [document properties](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#workbook-properties-and-ownership) include `language`, `contentStatus` and `revision`. A revision such as `42` reads back as a number. Labels such as `"0020"` keep their leading zeros.

Buffered XLSX edits preserve the Office theme family name and its family and variant identifiers in `workbook.model.themes.theme1`. Use `workbook.clearThemes()` to restore the default Office theme on export. Other theme extensions may be discarded.

**Keep the original file.** Export rebuilds supported workbook data. Custom document properties, unsupported print settings and unsupported formatting can be lost. Macros, slicers and other content that the model cannot hold are skipped without a warning. A what-if data table keeps its computed value without its inputs. See [limits and preservation](https://github.com/TheGU/excelts/blob/main/docs/READER.md) before processing external workbooks.

ExcelTS reads ExcelJS data bars with an empty extension ID. A nonempty ID with no matching extension can occur after a second save in ExcelJS. ExcelTS then keeps the standard bar.

For a single uncompressed XML part, `xlsx.parseWorkbook`, `xlsx.parseRels` and `xlsx.parseSharedStrings` accept async streams of text, UTF-8 bytes or both. Legacy readable Node streams also work. Pass a stream even for a single XML string. Optional read limits count the UTF-8 bytes. They require standard OOXML namespaces and return [detached records](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#standalone-xml-parts). Relationship targets are untrusted strings. These helpers do not open links or validate the surrounding package.

Use [`xlsx.reconcile(records)`](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#intermediate-records) only for trusted, detached ExcelJS parser records. It connects sheets, shared values and related parts in place. Use `xlsx.load` or `xlsx.read` for workbook files.

For an existing archive integration, [individual part writers](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#individual-package-writers) accept a destination with `append(data, { name })`. Prepare a detached model once and use the same adapter for all parts. This buffers the package in memory and requires embedded images. The caller closes the archive.

### Charts, shapes and pivot tables

ExcelTS keeps the charts, shapes, text boxes, connectors, groups, SmartArt and pivot tables of a loaded XLSX file and writes them again on save. Use this to fill in a template that you made in Excel:

```js
const workbook = new ExcelTS.Workbook();
await workbook.xlsx.readFile('sales-template.xlsx');
workbook.getWorksheet('Data').getCell('B2').value = 120;
await workbook.xlsx.writeFile('sales.xlsx'); // Has the charts of the template
```

- `getCharts()` lists the charts, `getShapes()` the [shapes and text boxes](#add-shapes-and-text-boxes) and `getPivotTables()` the pivot tables, and you can remove them. You can also create [charts](#charts), shapes and [pivot tables](#add-a-pivot-table). You cannot list or create the other objects. All of them belong to their sheet and disappear when you remove it.
- `worksheet.model` and `workbook.model` carry them in the field `preserved`. Copy this field as it is.
- By default, inserting or deleting rows and columns changes neither the references nor the position of these objects, so keep the source ranges in place. With [`adjustReferences`](#moving-references-with-rows-and-columns), both move with the cells. Renaming a sheet never changes the references.
- A chart stores the values that it last showed. Excel reads the cells again when it opens the file. A pivot table shows its old result until you refresh it, unless it is set to refresh on opening.
- An object is dropped if it needs something that ExcelTS does not keep, such as a form control, a slicer, a linked picture, another workbook or an external data source. The conditional formats of a pivot table stay on their cells but no longer grow with the table.
- `getImages()` still lists the last picture inside a group. If you change that picture, it replaces the group in the saved file.
- Files in the Strict Open XML format lose these objects. Save them as a normal workbook in Excel first.
- The streaming reader and writer do not carry these objects. The streaming writer can create new charts and shapes.
- To load a file without its drawings, pass `{ ignoreNodes: ['drawing'] }`.

LibreOffice and openpyxl read the saved files. They were not checked in desktop Excel.

### Add shapes and text boxes

```js
const workbook = new ExcelTS.Workbook();
const sheet = workbook.addWorksheet('Data');
sheet.addShape({ textBox: true, text: 'Read me first' }, 'B2:D5');
sheet.addShape(
  {
    type: 'rightArrow', // default 'rect'
    text: 'Next', // or { richText: [...] } as in a cell
    fill: { argb: 'FFFFF2CC' }, // null for none
    line: { color: { argb: 'FFBF9000' }, width: 1, style: 'dash' }, // null for none
    font: { size: 14, bold: true, color: { argb: 'FF000000' } },
    align: { horizontal: 'center', vertical: 'middle' },
    altText: 'Go to the next step',
    rotation: 0,
  },
  'F2:H5',
);
await workbook.xlsx.writeFile('notes.xlsx');
```

`type` is one of the 187 shape names of the file format, such as `roundRect`, `ellipse` or `line`. `textBox: true` gives the white fill and thin line of a text box. Other shapes take the accent color of the theme and white text, so set a font color with a light fill. A line width is in points. A line break starts a paragraph. The position is the same as for a picture.

`sheet.getShapes()` lists added shapes and the loaded ones that are not part of a group. `sheet.removeShape(shape)` removes one. A loaded shape that you leave alone keeps all of its look, and you can move it through `shape.range`.

To change a shape, remove it and add another. The `options` of a loaded shape hold only what is listed above. A replacement loses the rest, such as shadows, gradients, links, a linked cell, text margins, vertical text, changed arrow heads or corners, its name and its place below other objects. A color with effects other than lightness is left out. So are connectors, which include the lines that Excel draws.

`worksheet.model` and `workbook.model` carry added shapes in `shapes`. The streaming writer adds them until `sheet.commit()`.

LibreOffice shows the new shapes. [A sample](https://github.com/TheGU/excelts/blob/main/test/excel-sample.mjs) with a text box and an arrow opens in desktop Excel without a repair message.

### Add a pivot table

```js
const workbook = new ExcelTS.Workbook();
const data = workbook.addWorksheet('Data');
data.addRows([
  ['Region', 'Month', 'Amount'],
  ['East', 'May', 120],
  ['West', 'May', 80],
]);
const report = workbook.addWorksheet('Report');
report.addPivotTable({
  name: 'Sales', // default PivotTable1
  ref: 'A3', // first cell of the table, filters go above it
  source: 'Data!A1:C3', // or { table: 'SalesTable' }
  rows: ['Region'],
  filters: ['Month'],
  values: [{ field: 'Amount', function: 'sum', numFmt: '#,##0' }],
});
await workbook.xlsx.writeFile('report.xlsx');
```

The first row of the source holds the field names. A field is in at most one of `rows`, `columns` and `filters`. A value cannot take the name of a field. The functions are `sum`, `count`, `countNumbers`, `average`, `max`, `min`, `product`, `stdDev`, `stdDevP`, `var` and `varP`. `layout` is `compact`, `outline` or `tabular`. `style` takes a pivot style name such as `PivotStyleMedium9`, or null. `rowGrandTotals: false` drops the column of totals at the right, and `columnGrandTotals: false` the row of totals at the bottom.

**The file has no calculated cells.** It holds the definition of the pivot table, and the application calculates it on opening. LibreOffice does this too, but version 24.2 shows a wrong column when three values use one field. In the protected view of Excel the area stays empty until you enable editing. A program that only reads cells, such as ExcelTS, finds nothing there.

- ExcelTS reads the header row when it saves. A missing or repeated header fails the save with the cell address. So does one that is covered by a merged cell, because the file has no text there. This happens beside column groups (`children`), where a header without a group is merged down. Write such a column as `{ header: '', children: [{ header: 'Region' }] }`, which puts its text into the last header row. A table source grows with its table.
- ExcelTS does not know how far the calculated table reaches. Leave room below and to the right of it. Excel also fits the column widths to it.
- By default, inserting or deleting rows and columns changes neither `ref` nor a source given by address. With [`adjustReferences`](#moving-references-with-rows-and-columns), both move with the cells. Give a column that you insert into the source a header before you save. Renaming the sheet never changes the source.
- `sheet.getPivotTables()` lists added and loaded pivot tables, and loaded ones have `loaded: true`. `sheet.removePivotTable(pivot)` removes one. The cells of a loaded one stay. To change a pivot table, remove it and add another.
- `worksheet.model` and `workbook.model` carry added pivot tables in `pivotTables`.
- The streaming writer has no `addPivotTable`.

## Open and save files with a password

```js
await workbook.xlsx.readFile('report.xlsx', { password: 'secret' });
await workbook.xlsx.writeFile('copy.xlsx', { password: 'secret' });
```

`load`, `read`, `readFile`, `write`, `writeFile` and `writeBuffer` take `password`. An empty password counts as none, so the writers then save a plain file. A workbook does not remember the password of the file it came from. Pass it again when you save.

The writers encrypt as current Excel does: Agile encryption with AES-256 and SHA-512. The readers open Agile files (Excel 2010 and later) and Standard files (Excel 2007 and some other programs). They do not open RC4 encryption or old binary `.xls` files. As Excel does, they open files with the fixed password `VelvetSweatshop` without asking. See [reader errors](https://github.com/TheGU/excelts/blob/main/docs/READER.md#encrypted-files) for the error codes.

**Nobody can recover a lost password.** Neither ExcelTS nor Excel can open the file without it.

The streaming workbooks do not support passwords. The streaming writer and the other writers that cannot encrypt throw a `TypeError` when they get one. Browsers offer the needed Web Crypto functions only on HTTPS pages and other secure contexts. Some browsers, such as Chrome, have no AES-192, so they cannot open the rare files that use it. Excel itself has not checked the files that ExcelTS writes. LibreOffice and msoffcrypto-tool open them.

## Write a large XLSX file

```js
import { stream } from 'excelts';

const writer = new stream.xlsx.WorkbookWriter({ filename: 'rows.xlsx' });
try {
  const sheet = writer.addWorksheet('Rows');
  for (let i = 1; i <= 100000; i++) sheet.addRow([i, 'Row ' + i]).commit();
  await writer.commit();
} finally {
  writer.abort();
}
```

A row commit releases rows through that number. Finish edits before committing. The ZIP reaches the file or writable stream in blocks while rows are committed. Rows that the destination has not taken yet, and sheets that wait for an earlier one, go to private temporary storage, which can block on disk writes. Node sends data only when your code yields, so await something now and then in a long loop. Omit both destinations to collect the ZIP in memory. On this memory destination, both `writer.stream.read()` and `writer.stream.read(0)` consume all currently buffered bytes. Use `writer.stream.toBuffer()` for a copy that leaves the bytes available. It returns `null` when no buffer is retained. To monitor an unpiped memory export, attach a `data` listener right after creating the writer. It receives copies. Calling `writer.stream.pause()` suppresses these events until `resume()` while buffering continues. The memory destination also accepts `cork()` and `setEncoding()`. A corked commit can finish and the ZIP stays binary for every encoding label. You can also call `writer.stream.pipe(destination)` before or after commit, or use `writer.stream` as the source of `pipeline`. Await `finished(destination)` from `node:stream/promises` to check delivery. Styles and shared strings default off. See the [streaming lifecycle and limits](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md) and [measurements](https://github.com/TheGU/excelts/blob/main/docs/BENCHMARKS.md).

Use `writer.addWorksheet('Labels', { useSharedStrings: true })` for repeated text. Use `{ useSharedStrings: false }` for a sheet of mostly unique identifiers to keep those strings out of the shared table. Other sheets inherit the writer setting when created. Changing `sheet.useSharedStrings` later affects all pending rows released by the next commit, including rows created before the change. You can read `sheet.startedData`, `sheet.hasComments` and `sheet.committed` to check progress. Edit groups and rules through `sheet.conditionalFormatting` until sheet commit. Commit validates the current rules, assigns missing priorities and saves a separate copy for output. After workbook commit, `sheet.rId` identifies its relationship in the XLSX archive.

Use `writer.addWorksheet()` and commit rows to populate a streaming workbook. Assigning a document snapshot with worksheets to `writer.model` stores a detached copy for inspection. It leaves pending and committed rows alone. For custom themes and workbook names, assign a model with no worksheets before adding the first sheet or staging media. See [streaming model behavior](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#writer-model-assignment).

If you pass both `stream` and `filename` to `WorkbookWriter`, only the stream is used. A failed stream write rejects the commit and leaves the fallback path untouched. With no stream, an omitted or empty filename keeps the complete workbook in memory. Use a nonempty path or a writable stream for large files.

With `useStyles: true`, `writer.styles.addStyleModel(style)` registers a format and returns its ID. Rows with the same format reuse it. Read `writer.styles.xml` or call `writer.styles.toXml()` for a string snapshot of the registered styles. Use `writer.styles.render({ writeXml: xml => parts.push(xml) })` to send a complete snapshot to a synchronous XML writer. After workbook commit the snapshot matches the saved `xl/styles.xml` part. Set `styles: 'cache'` on the reader to use `reader.styles.getStyleModel(id)`. See the [style lookup behavior](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#style-lookups) for defaults and conditional formats.

Inspect `writer.sharedStrings.count` for distinct labels and `writer.sharedStrings.totalRefs` for all registrations, including repeats. `writer.sharedStrings.add(value)` registers a label and returns its zero-based index. The live lists `writer.sharedStrings.values` and `writer.commentRefs` are read-only. The first committed note on a sheet registers its comments and drawing part names.

Set streaming column widths, visibility, outline levels and styles before committing the first row, even a blank row. Later style edits can affect subsequent cells. A sheet with no rows omits column definitions.

Calling `sheet.commit()` saves the filter, validation rules, worksheet protection, row breaks and background selection. Later edits to those settings do not change the file. Await `sheet.protect()` before committing a protected sheet.

You can `await writer.promise` before adding sheets. This prepares the Office theme and root relationships. Await `writer.commit()` for delivery. With a `zip` option, `writer.zipOptions` exposes a read-only snapshot of supported settings. Streaming compression defaults to level 1.

Attach `writer.zip.pipe(destination)` right after creating the writer, before any `await`, for a second copy as the ZIP is generated. Use `writer.zip.pointer()` to check bytes produced and `writer.zip.on('progress', ({ entries }) => console.log(entries.processed))` to count completed parts. The [archive observer](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#archive-observers) keeps package contents under workbook control.

For a consumer that requires a ZIP64 end record, set `zip: { forceZip64: true }` on the streaming writer. This keeps the ordinary entry format and current size limits. ZIP comments, STORE and DEFLATE compression levels are supported. ZIP entries record the current UTC time. Set `zip.forceLocalTime` to true to use the host’s local clock. This leaves the workbook creation and modification properties unchanged. The Node streaming writer also accepts [zlib settings](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#node-compression-settings) such as `zip: { zlib: { level: 3, strategy: 1, windowBits: 13 } }`. Each entry must end with a complete stream and be readable without a preset dictionary.

To copy the uncompressed worksheet XML, attach a separate Node writable with [`sheet.stream.pipe(destination)`](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#worksheet-xml-pipes) before writing any rows. The copy receives the same bytes as the archive, at the same time. Await `writer.commit()` for delivery. Detach a specific destination with `sheet.stream.unpipe(destination)`.

Use `writer.abort()` to cancel a streaming workbook. As in ExcelJS, `sheet.stream.destroy()` emits a `close` notification and leaves the worksheet open for more rows. Use `sheet.commit()` to finish it.

Calling `sheet.destroy()` on a streaming reader or writer throws and leaves the sheet intact. To remove a sheet intentionally in ExcelTS, call `writer.removeWorksheet(sheet.id)`. A streamed sheet can only be removed until its first block has been sent. For a regular document worksheet, `sheet.destroy()` removes the sheet.

Call `sheet.stream.toBuffer()` to inspect a copy of the active worksheet XML bytes. The default window holds up to 64 KiB. It can start or end inside a row or UTF-8 character. A corked sheet retains additional blocks on temporary disk. Taking a snapshot then allocates the full retained size in memory. Calling `uncork()` or committing the sheet clears the window. In ExcelTS, `sheet.stream.read(n)` consumes up to n observed bytes and `read()` drains the window. Neither changes the saved workbook. Avoid consuming worksheet reads on ExcelJS 4.4.0 because they can remove XML from the saved file. For the complete XLSX file, await workbook commit and use the workbook output.

The writer also accepts [XML row fragments](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#worksheet-row-streams) through `await sheet.stream.write(xml)`. You may split a row across writes, including inside a UTF-8 character when sending bytes. On this stream, `setEncoding()` records a label and `cork()` leaves row processing enabled. Pass the input encoding to each write. For encoded strings, supply the encoding on each write, for example `await sheet.stream.write(chunk, 'base64')`. Encode each chunk independently. The decoded bytes must form UTF-8 XML. Unknown labels on strings and malformed encodings abort the writer. Use increasing row numbers. The adapter validates and commits each row as it closes. Finish any pending row before committing ordinary rows or ending the stream. XML rows can use shared string and style IDs already registered on the same writer. Use `writer.sharedStrings.add(text)` and, with styles enabled, `writer.styles.addStyleModel(style)` to obtain them. It does not expose the underlying ZIP stream.

In the browser, pass a `WritableStream` as `stream`, such as the one from `showSaveFilePicker().createWritable()` or one side of a `TransformStream`. Node takes such a stream too. File names, memory output and worksheet stream pipes need Node.

```js
const { readable, writable } = new TransformStream();
const blob = new Response(readable).blob();
const writer = new ExcelTS.stream.xlsx.WorkbookWriter({ stream: writable });
const sheet = writer.addWorksheet('Report');
for await (const item of items) sheet.addRow([item.name, item.total]).commit();
await writer.commit();
```

Start reading `readable` before the rows, as above. Rows that wait are kept in Blobs, outside the JavaScript heap. See [streaming in the browser](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#the-browser).

## Read XLSX rows

```js
import { stream } from 'excelts';

const reader = new stream.xlsx.WorkbookReader('users.xlsx', { styles: 'cache' });
for await (const sheet of reader) {
  for await (const row of sheet) console.log(sheet.name, row.number, row.values);
}
```

The reader also works in the browser. Pass it a `File` from a file input, a `Blob`, a `ReadableStream` such as `response.body`, or any async iterable of bytes. Only a file path needs Node.

```js
for await (const sheet of new ExcelTS.stream.xlsx.WorkbookReader(input.files[0])) {
  for await (const row of sheet) console.log(row.values);
}
```

After the workbook entry, `reader.model?.sheets` gives tab names, IDs, visibility and relationship IDs in workbook order. Read the model after iteration if the file places its workbook entry late. Each read returns a detached [metadata snapshot](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader-workbook-metadata). Rows can be read during worksheet iteration or [after the loop](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#sheets-read-after-the-loop). The reader keeps no worksheet bodies in this snapshot. If you assign a document to `reader.model`, the reader exposes a detached copy until the next workbook entry completes. Check `model && 'worksheets' in model` for an assigned document before using sheet relationship IDs from parsed metadata.

During iteration, `reader.stream` identifies the input and `reader.workbookRels` lists validated workbook relationships. The sheet's `iterator` is the same byte source consumed by the row parser. Read it directly only if you are handling the XML yourself.

For uncompressed worksheet XML, construct `new stream.xlsx.WorksheetReader({ workbook, id: 1, entry: source, options: { worksheets: 'emit' } })`. Use an async stream of text, UTF-8 bytes or both, or a legacy readable Node stream. The runtime alias `iterator` also works in place of `entry`. The reader exposes the original source as `sheet.iterator`. ExcelJS 4.4.0 declares this constructor but omits it from its root export.

With `styles: 'cache'`, inspect `reader.styles.xml` after the reader passes the styles entry. It starts with the validated source XML. Initial and ignored views have a local registry for `addStyleModel` and `addDxfStyle`. Cached views reject new cell formats and can append differential formats to an existing populated table. Registrations change the view’s XML and lookups only. ExcelTS snapshots inputs and leaves the view unchanged on failure. Treat the XML as untrusted workbook content. See [style lookups](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#style-lookups).

Streaming sheets may arrive out of workbook order. A sheet encountered before workbook relationships or cached shared strings is deferred. Use the sheet name or ID to select it. See [reader behavior](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader).

With `hyperlinks: 'emit'`, a workbook emits a [relationship reader](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader) for each worksheet relationship part. Call its `read()` to emit link targets or consume its `iterator` to inspect the original XML. They share one pass. ExcelTS also supports `count` and `each()` after consumption.

Set `worksheets: 'emit'` explicitly for rows. Direct readers using `iterator` skip rows when the option is omitted. The `entry` alias and WorkbookReader default to emitting them. On a direct reader, use `{ worksheets: 'ignore', hyperlinks: 'cache' }` to collect links by address without constructing rows. Read `sheet.hyperlinks?.A1` after parsing. The cache is absent in other modes. Use `hyperlinks: 'emit'` to receive events instead.

A hyperlink can cover a rectangle. The streaming reader reports it once with its original reference, such as `sheet.hyperlinks?.['A1:B2']`. Buffered document import gives the link to each cell of the rectangle. In a range of more than 1,000 cells, only cells that exist get it.

Worksheet XML can store a shared-string index in place of text. A direct worksheet reader returns `{ sharedString: index }` without a cache. To resolve text and rich formatting, pass the WorkbookReader that cached the strings from the same file as `workbook`. The direct reader uses that table even when its own `sharedStrings` option is set to `ignore`.

To recover date values and cell formats from separate worksheet XML, pass a WorkbookReader that read the same file with `styles: 'cache'`. The worksheet uses the owner's cached styles and date system. If the owner ignored styles, dates remain numeric serials. A plain Workbook has no style table. ExcelTS reads raw numbers by default and rejects missing style IDs when you explicitly request cached styles. ExcelJS can throw on styled cells with a plain owner.

A filename or async byte stream is staged on private temporary storage before the first sheet. Each sheet can be read once, in the loop or after it. [Unread sheets](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#sheets-read-after-the-loop) keep the staged file until they are read, for at most `limits.timeoutMs` (5 minutes by default) after the loop. By default the reader caches shared strings and ignores styles. Set `styles: 'cache'` for date conversion. The [input limits](https://github.com/TheGU/excelts/blob/main/docs/READER.md) also apply here. Rows can arrive before the worksheet checksum or later records have been verified. See [events, cleanup and limits](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader).

With `sharedStrings: 'emit'`, rows contain `{ sharedString: index }` references. Use `reader.on('shared-strings', ({ index, text }) => ...)` with `await reader.read()`, or handle `eventType === 'shared-strings'` in a `reader.parse()` loop. ExcelJS 4.4.0 only delivers the raw `{ index, text }` records through `parse()`. ExcelTS preserves those fields too.

Streaming readers support Node's `once`, `on` and listener inspection helpers. Register callbacks before calling `read()`. Use direct async iteration for large sheets because an event iterator can queue rows faster than you process them. See the [reader events guide](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md#reader) for rejection handling and differences in EventEmitter inheritance.

## CSV files and streams

```js
const data = new ExcelTS.Workbook();
await data.csv.readFile('input.csv', {
  sheetName: 'Import',
  map: (value) => value, // Keep leading zeros and date-like identifiers as text.
});
await data.csv.writeFile('output.csv', {
  sheetName: 'Import',
  escapeFormulas: true,
  formatterOptions: { writeBOM: true, rowDelimiter: '\r\n' },
});
```

`csv.read` accepts async chunks of bytes or text. An import adds its worksheet when the read starts, so parallel imports keep the order of the calls. A failed import removes the worksheet. The defaults allow 256 MiB and 5 million fields. Configure `maxInputBytes`, `maxCells` or `signal` as needed. Aborting a pending CSV read rejects with the signal reason and removes the worksheet. A cell holds at most 32,767 characters. A custom `map` can shorten or parse a longer field. A CSV with more records than a worksheet has rows fails. Set `parserOptions.maxRows` to import only the first records. ExcelTS destroys the active Node input or cancels and unlocks its web stream. Without a custom map, empty fields become blank and recognized numbers, dates, lowercase booleans and Excel errors become typed values.

For CSV byte input, set `parserOptions: { encoding: 'utf16le' }` for UTF-16LE files. The aliases `utf-16le`, `ucs2` and `ucs-2` also work. As in Node, `ascii` clears the high bit and `latin1` or `binary` maps each byte directly to a character. For Windows text that uses byte 0x80 for the euro sign, specify `windows-1252`. The labels `hex`, `base64` and `base64url` convert input bytes to those text representations before parsing. Other labels use TextDecoder, with UTF-8 by default. Invalid byte sequences fail the import. Text chunks are already decoded.

CSV export selects a worksheet by exact, case-sensitive `sheetName`. An empty name now falls back to `sheetId`, then to the lowest worksheet ID if no ID was supplied. A nonempty name that has no match exports no worksheet rows. Validate user-supplied names before exporting so an empty selection cannot accidentally export a different tab.

As in ExcelJS, a CSV date without an offset is local time, while XLSX files hold UTC. East of UTC, `2020-01-02` therefore becomes the evening of January 1 in a saved workbook. To keep the day, build the date in a `map`, for example `new Date(value + 'T00:00:00Z')`.

CSV import keeps the original text if a date falls outside 1900–9999 after conversion to UTC. This can happen at local midnight on January 1, 1900. Historical local output uses the local clock with ExcelJS's quarter-hour rounding for zone labels. Use `dateUTC: true` for exact historical instants.

A CSV `map(value, index, row)` callback receives the current record with zero-based indexes. On input the fields are strings. On output the row holds worksheet values. You can change a later field before the mapper reaches it. Assigning a field in the output array leaves the worksheet unchanged.

For tab-separated input with literal quotes or JSON fields, use `parserOptions: { delimiter: '\t', quote: false }`. Both `false` and `null` disable quote handling. Delimiters and newlines still separate fields and records. A custom map can convert selected JSON strings into cell values.

Each CSV import reads parser settings once before opening the input. For example, changing `parserOptions.trim` or `parserOptions.ignoreEmpty` inside a mapper affects the next import that reuses those settings. The current import keeps its original settings.

The parser ignores whitespace outside quoted fields. A blank or whitespace-only line keeps its row position and passes no values to the mapper. Trailing spaces alone at the end of the file do not start a new row. A first field of only unquoted spaces before the delimiter becomes an empty field. Other unquoted fields keep whitespace unless trimming is enabled. `skipLines` counts complete records before headers, so a quoted newline stays within one record. Header options keep values in positional columns. See the [CSV behavior differences](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#csv) for strict column checks and object mode.

All CSV writers return or send UTF-8 bytes, even with `encoding: 'latin1'` or `encoding: 'utf16le'`. As in ExcelJS 4.4.0, only `csv.writeFile` validates the encoding label. Use `formatterOptions: { writeBOM: true }` to include a UTF-8 byte order mark. `csv.write` ends a Node writable. Export buffers the result. Spreadsheet applications may interpret formula-like CSV fields when opening a file. For ExcelJS compatibility, output preserves those strings by default. `escapeFormulas: true` prefixes an apostrophe to strings beginning with equals, plus, minus, at sign, tab or carriage return. Test the resulting file in the intended application when handling untrusted data.

CSV export keeps the date format, UTC setting, blank-row policy and formatter flags selected at the start of each write. If a mapper or transform changes those settings, the changes take effect the next time you reuse the options. The same date format applies when checking the merged byte limit.

CSV export repeats the top-left value across each merged area, even when the other cells have never been accessed. To bound expansion, `maxMergedCells` defaults to 5 million field positions, counting from column A through the last merged follower on each affected row. `maxMergedBytes` defaults to 256 MiB of repeated UTF-8 values before custom maps, row transforms and quoting. Neither option limits ordinary rows or the final file size.

Use `dateFormats: ['DD MMM YYYY h:mm A']` to import dates such as `29 Feb 2024 12:03 PM`. For UTC output, use `dateUTC: true` with `dateFormat: 'YYYY-MM-DD[T]HH:mm:ss[Z]'`. Month and weekday names use English. For reliable import, put the weekday after a named date, as in `D MMM YYYY ddd`. ExcelJS and ExcelTS leave `Wed 10 Jul 2024` as text with `ddd D MMM YYYY`, but accept `Wed, 10 Jul 2024` with `ddd, D MMM YYYY`. Repeated fields must agree. With `YYYY-MM-DD MMMM`, `2024-07-10 July` is a date and `2024-07-10 June` stays text unless a later format matches.

Put literal labels in brackets in CSV date formats. For example, `YYYY [Q]` reads `2024 Q` as January 1, 2024. With `YYYY Q` the same value stays text. Use `SSS` for three-digit milliseconds. A suffix of `.SS` or `.S` does not read a fractional second. A later entry in `dateFormats` can still match.

Custom input formats can omit date components. `HH:mm` uses today's local date, `MM-DD` uses the current year and `MMMM` uses the first day of the named month this year. A date that is invalid this year, such as February 29 in a non-leap year, stays text. Empty fields become null and numeric fields convert to numbers before date parsing. An explicit format such as `[true]` takes priority over boolean and error recognition. With that format the text `true` becomes local midnight today. Omit the format to receive a boolean. For repeatable historical imports, include the full date or supply a custom map.

Use `formatterOptions: { headers: true, transform: ([id, name]) => ({ id, name }) }` to export named columns. An explicit header list selects and reorders object fields. Set `writeHeaders: false` inside `formatterOptions` to use those keys without printing a header. For array rows, `headers: true` uses the first row to select column positions. Supply a complete header list if that row has gaps or fewer fields than later rows. A transform can return null, false or an empty string to skip a row. For callback-only transforms, type the options as `CsvWriteOptions` or pass them directly to the writer. The named `FastCsvFormatterOptionsArgs` interface requires a transform that also accepts a single argument. See [CSV compatibility](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#csv).

## Formatted reports

The [orders example](https://github.com/TheGU/excelts/blob/main/examples/report.mjs) uses a merged title, custom row heights, a frozen header, dates, currency, cached totals and a link. After building, generate it from the repository root with the following command.

```sh
node --input-type=module -e "import {orderReport} from './examples/report.mjs'; await orderReport().xlsx.writeFile('orders.xlsx')"
```

```js
sheet.views = [{ state: 'frozen', ySplit: 1 }];
sheet.getCell('A1').font = { bold: true, color: { argb: 'FF173449' } };
sheet.getCell('B2').value = new Date('2026-12-14T10:30:00Z');
sheet.getCell('B2').numFmt = 'yyyy-mm-dd hh:mm';
sheet.getCell('C2').value = { formula: 'SUM(2,3)', result: 5 };
sheet.fillFormula('D2:D4', 'C2*2', [10, 12, 14]);
sheet.fillFormula('E2:E4', 'C2:C4*2', [10, 12, 14], 'array');
sheet.getCell('D2').value = { text: 'Project', hyperlink: 'https://github.com/TheGU/excelts' };
```

- When reading XLSX labels with pronunciation guides, ExcelTS keeps the base text and rich formatting. Saving drops the phonetic guides and their settings. Keep the original if you need those annotations.
- Assign `cell.value = { richText: [{ text: 'Draft', font: { bold: true } }] }` and edit runs through `cell.value.richText`. Assigning the same object to two cells shares changes. Copying a row, worksheet or workbook with `target.model = structuredClone(source.model)` keeps shared labels, run arrays, individual runs and fonts linked inside the copy. Editing the copy leaves the original untouched. After XLSX import, cells referencing the same shared string share edits. Inline strings stay independent. See [rich text checks](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#rich-text-edits).
- You can start with `cell.value = { richText: [] }` and add runs later. With no runs, a shared string reloads as `''` and an inline value reloads as `null`. Use `[{ text: '' }]` for a run that stays editable after reloading.
- Assign `{ error: '#SPILL!' }` to a cell or a formula’s `result`. ExcelTS also accepts `#GETTING_DATA`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#UNKNOWN!`, `#BUSY!` and `#CONNECT!` in those positions. Use `CellValue` for these records. The `ErrorValue` enum and `CellErrorValue` interface keep their seven ExcelJS codes. CSV input treats the eight extra labels as text.
- `cell.toCsvString()` returns one string. Booleans become `'0'` or `'1'` and rich text is quoted. For CSV files, use `workbook.csv.writeBuffer()` or a writer. These methods handle delimiters and row formatting separately.
- Set `report.model = { ...report.model, localDefinedNames: [{ name: 'Rate', ranges: ['Inputs!$A$1'] }] }` to define Rate on the report tab. Use sheet-qualified addresses, even for cells on the same tab. The referenced tab can differ from the owner. Each entry accepts optional `hidden` and `comment` fields. Workbook names and `cell.names` remain global. ExcelJS 4.4.0 merges scopes when it reads the file.
- Store named numbers, booleans and text on the workbook or worksheet model with `definedNameConstants`. For example, `book.model = { ...book.model, definedNameConstants: [{ name: 'TaxRate', value: 0.07 }] }` sets a workbook constant. Assigning the workbook model rebuilds worksheets, so reacquire worksheet handles afterward. Names can have optional `hidden` and `comment` fields. A constant and a range cannot share a name within one scope. ExcelTS preserves formulas that use constants without evaluating them. ExcelJS 4.4.0 drops these constants on save.
- Use `definedNameFormulas` on the workbook or worksheet model for [named expressions](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#defined-names). For example, `book.model = { ...book.model, definedNameFormulas: [{ name: 'Revenue', formula: 'SUM(Report!$B$2:$B$10)' }] }` defines Revenue. A formula can also refer to a table by name, as in `SUM(Sales[Net, USD])`. Omit the leading equals sign. ExcelTS preserves the expression without calculating it. Update the text yourself if you rename tabs or shift its inputs. ExcelJS 4.4.0 can turn a formula into an incorrect range on save.
- Workbook ranges also support `hidden` and `comment`. Edit a snapshot of `book.definedNames.model` and assign it back to save the changes. For example, `book.definedNames.model = [{ name: 'Rate', ranges: ['Inputs!$A$1'], hidden: true, comment: 'Tax rate' }]` replaces all workbook ranges. A hidden name still works in formulas. Removing its last address clears the comment and visibility. Saving through ExcelJS 4.4.0 drops both fields.
- Pass an explicit name to `workbook.definedNames.add(address, name)`. Omitting it creates the literal workbook name `undefined` for compatibility with ExcelJS 4.4.0.
- Use `cell.worksheet.name` or `cell.fullAddress.sheetName` for the owning tab. Earlier ExcelTS pilots also returned that name from `cell.sheetName`. This property now matches ExcelJS as a temporary label that starts unset and is omitted from XLSX. To clear row or column grouping, set `outlineLevel` to `undefined` or `0`.
- For a registered name, `workbook.definedNames.matrixMap.Totals?.sheets.Orders?.[3]?.[3]` looks up C3 without allocating worksheet cells. The registries are read-only. Edit a name through the matrix or its indexed grid.
- Use `workbook.definedNames.getMatrix('Totals').findCell('Orders!C3')` to look up a named address without creating it. Use `getCell` on the matrix to add the address. Indexed reads on `findSheet` and `findSheetRow` views follow matrix edits. On a matrix row, assign a matching address record to add a name at that column or delete the entry to remove it. Removing a cell leaves the row and its length intact until you shorten or delete the row. Only named addresses survive an XLSX round trip. Use `Object.keys(grid)` for row numbers and `delete grid[3]` to remove row 3 from that name. Assigning a sparse row copies its matching address records. Shortening the grid removes rows at or above its new length. Use matrix methods for structural edits.
- A wrapper can forward `string | Location` to named-range and matrix methods. Pass a sheet-qualified rectangle when adding a range. For a single point, include `sheetName`, `row` and `col`. ExcelJS’s `Location` type hides these fields. A rectangle alone cannot select a worksheet.
- Use `matrix.findSheet({ sheetName: 'Orders' }, true)` to create or reuse an empty grid for an existing worksheet. Omit the second argument to look up a grid without creating it. A qualified rectangle also selects its sheet without adding cells. Matrix and defined-name methods accept points such as `{ sheetName: 'Orders', row: '3', col: '2' }`. Use positive decimal strings without leading zeros or numeric indices. ExcelTS returns numeric row and column coordinates.
- Use `grid.push(undefined, [])` to start an empty one-based grid with a row at index 1. Then `grid[1].push(undefined, { sheetName: 'Orders', row: 1, col: 1, address: 'A1', $col$row: '$A$1' })` names A1 on Orders. Each batch checks all addresses before applying changes. ExcelTS treats `undefined` as a hole, including at index zero.
- Use `grid.fill(undefined, 2, 5)` to clear rows 2 through 4 of a name without moving later rows. Use `row.fill(undefined)` to clear every address in one row. Both keep the array length. ExcelTS leaves sparse holes where ExcelJS stores explicit undefined entries. A retained ExcelTS row follows its worksheet coordinate after a grid clear. ExcelJS retains the old row separately.
- In a nonempty named grid, `grid.unshift(undefined)` moves the named rows down one and updates their addresses. `grid.shift()` moves them back up if slot 1 is empty. An allocated row, even one with no cells, cannot move to the reserved slot zero. On a matrix row these methods move addresses horizontally. They leave worksheet data and other names alone.
- On a live named range, `grid.reverse()` and `row.reverse()` reverse holes and empty slots around a fixed center. A reversal that would move a named address or place a row at index zero throws before changing the range. Use a separate array for a reordered list of addresses.
- Use `grid.copyWithin(3, 0, 1)` to clear row 3 of a named range by copying the empty slot at index zero. The grid length stays the same. The same operation on a matrix row clears its third column. Copying a named address to a different position throws before any names change.
- Call `grid.pop()` on a named range grid to remove its last row and return an independent sparse array. It keeps empty slots and any point metadata. A missing row returns `undefined`. On a live row, `row.pop()` removes the last address or empty slot. Use `grid.splice(-3)` to remove the last three slots and get their rows with holes preserved. This returns every removed point in memory. To discard a large suffix, shorten `grid.length` directly. To replace rows in place, pass as many rows as you remove, for example `grid.splice(4, 1, replacement)`. Each point must match its new coordinate. ExcelTS validates the full replacement before changing any row. For example, `grid.splice(4, 1)` removes row 4 and shifts later names up one row within that grid. Use one-based indexes. To move names left in just row 2, use `grid[2].splice(4, 1)`. A point at F2 moves to E2 in memory and in the saved workbook. ExcelJS 4.4.0 keeps its old address. For structural column shifts across all rows use `matrix.spliceColumns`.
- For a local array, `matrix.findSheetRow(grid, { row: '4' }, true)` creates or reuses row 4 without registering any worksheet or named range. Pass `false` to leave missing rows empty. A grid returned by `matrix.findSheet` stays tied to its worksheet.
- `workbook.definedNames.forEach((name, point) => ...)` visits names in registration order and addresses in row order within each sheet. Use `point.address` for the A1 coordinate. If you add a name inside the callback, the next walk will see it.
- `workbook.definedNames.getRanges('Totals').ranges` returns absolute addresses. For irregular shapes, each rectangle extends down first and then right. Removing a single point from a large range keeps the remaining coverage sparse.
- `matrix.findRowCell(row, address, true)` updates workbook names only when the row is a live matrix view. A plain array receives the record locally. Decimal row and column strings are accepted for this helper. With `false`, a falsy slot reads as `undefined` and stays unchanged. With `true`, the helper fills that slot. A truthy entry is returned as supplied. Narrow the result before using it when the array is typed as `unknown[]`.
- Assigning `workbook.definedNames.model` replaces the registry after validation. If a name appears twice, its last range list wins. Look up the matrix again to edit the replacement. Previously held matrices keep their original addresses and templates.
- To attach session-only data to new named points, set `matrix.template = { tags: [] }` before calling `matrix.getCell('Orders!C3')`. Each new point gets its own JSON copy. Adding a range through `workbook.definedNames.add` or `addEx` applies the current template to newly covered cells. Adding a rectangle directly through `matrix.addCell` or `matrix.addCellEx` skips the template, as does `matrix.getCellAt`. Excel files preserve the named ranges and omit the custom data.
- Document workbooks reject `book.worksheets = list` in both libraries. Use the worksheet methods to edit tabs. A streaming writer or reader can retain a caller-supplied list by reference. It has no effect on output or incoming rows. Use `writer.getWorksheet(id)` for a registered worksheet and iterate the reader for uploaded sheets. Use `instanceof ExcelTS.stream.xlsx.WorkbookWriter` to identify a writer.
- Use `book.worksheets[0]` for the first tab. In a document workbook, set `sheet.orderNo` to change the tab order without changing the worksheet ID. Lower numbers appear first. Equal numbers use ascending IDs. When assigning `book.model`, supply worksheet bodies in `worksheets` and optionally order tabs with `sheets: [{ id: 2 }, { id: 1 }]`. Omitting the list orders tabs by ID. `book.getWorksheet()` selects the lowest ID even after a reorder.
- Set `book.views = [{ activeTab: 0 }]` to select the first tab. An empty list leaves workbook window settings to the spreadsheet application. Workbook model copies preserve repeated window objects and dates shared by document properties, cells and validation rules. Editing a shared date or window in the copy leaves the original workbook unchanged. Set a window’s `visibility` to `visible`, `hidden` or `veryHidden`. ExcelTS checks the value at model capture and export. For a red worksheet tab use `properties: { tabColor: { argb: 'FFFF0000' } }`. The seven-digit color in the ExcelJS example fails ExcelTS validation.
- Set `creator` and `lastModifiedBy` explicitly for reports that need attribution. Document snapshots and exports use `Unknown` for missing or empty authors. The streaming writer defaults both to `ExcelJS` for compatibility. You can pass both names and the creation, modification and last print dates in [writer options](https://github.com/TheGU/excelts/blob/main/docs/STREAMING.md).
- To copy a worksheet from another workbook, assign `target.model = source.model`. The receiving tab keeps its ID, position and visibility. The source supplies the contents and name. Pass `{ ...source.model, name: target.name }` to keep the existing name, or omit the name for an ID-based default. Reacquire rows and cells after a successful copy.
- You can pass an ExcelJS `WorksheetModel` directly to `target.model`. Use the complete runtime snapshot to keep rows, tables, validation, conditional formatting and protection. Omitting any of these clears that section. Worksheet pictures need matching image registrations in the destination workbook. Copy the entire workbook to transfer the registrations too.
- To migrate an ExcelJS workbook, assign `target.model = legacy.model`. ExcelTS accepts the actual snapshots and the declared live worksheet list. A theme list may be empty for the default or contain one validated XML document. Keep image registrations embedded. On a streaming writer, a model with sheets stays separate from rows being written.
- Use `copy.model = workbook.model` to [transfer an in-memory workbook](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#worksheet-and-workbook-models). Embed file-based pictures as bytes first. Use trusted records and reacquire worksheet handles after replacement. If two tabs share worksheet properties, views, an object filter, page setup or header and footer settings, editing either tab in the copy updates the other. A color shared by a tab and a cell font stays linked too. The source stays unchanged. XLSX files store these settings separately for each tab.
- Use `sheet.getRow(4).addPageBreak()` for a manual break across the sheet. ExcelTS imports the ExcelJS default through column XFD from XLSX or a fresh model. ExcelJS 4.4.0 drops breaks when it reads a file, so copy the model before reloading it there.
- Use `sheet.mergeCells('B2:C3')` for a visible merge in both document and streaming output. [Direct cell links](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#cell-and-row-lifecycle) share the value in memory and can keep separate styles. When importing a fresh ExcelJS model, preserve style sharing with `structuredClone`. Buffered XLSX output saves a direct group as a merge when every follower points to its top-left cell, the rectangle has no gaps and it avoids tables. Streaming output omits direct links. When you duplicate a row containing a direct link, the copies hold ordinary values and the original link stays in place. Unlink the cells first if the edit would move or overwrite either endpoint. ExcelJS can expand a sparse link into a rectangle on export. ExcelTS leaves sparse or reversed links out of the merge list to avoid hiding other cells. Their followers reload as blanks.
- During `insertRows` and `spliceRows`, input getters see earlier inserted rows and cells already filled in the current row. ExcelTS reads each keyed value once. ExcelJS can read it twice. After a shrinking splice ExcelTS returns the final allocated row from `lastRow` where ExcelJS can return `undefined`.
- When an input getter appends rows during `insertRow`, `insertRows` or `spliceRows`, the new rows follow the shifted worksheet tail, including merged cells. A getter cannot insert or delete rows or columns there. A failed splice preserves completed writes beyond the old end. Positions it would have freed remain unchanged. Wait for the edit to finish before committing streaming rows.
- When a cell getter calls `sheet.addRow` while another row is being added, the outer row keeps its position and the nested row follows it. A failed batch leaves completed nested writes in place. If the getter writes directly to a reserved row or merges it with another row, ExcelTS rejects the pending batch to protect that edit.
- In `sheet.addRows(batch, 'i')`, each added row inherits styles from populated cells in the previous row. Use `'i+'` to include empty cells through its last column. This can allocate many cells in wide sheets. A hole in the batch skips a row input. Use an explicit `undefined` to append a blank row.
- Use `sheet.insertRows(2, batch, 'i')` to give the whole batch the preceding row's styles. Use `'o'` to inherit each displaced row's styles. Add `+` to include empty cells. Plain insertions and row replacements retain the height at each destination. Displaced rows keep their own heights. ExcelTS returns `[]` for an empty batch. ExcelJS can return `undefined`.
- A multi-line `column.header` shares its array with `column.headers`. Editing that array changes the column metadata. To write the revised text to the worksheet, assign the original string array to `column.header` again. Existing header cells are preserved when columns move.
- When assigning `column.values`, an array hole leaves the old value alone. An explicit `undefined` or `null` clears it. For example, `column.values = [undefined, , 'new']` clears row 1, preserves row 2 and updates row 3. If index zero is absent, indices are worksheet row numbers.
- After a shrinking splice, `row.cellCount` and `sheet.columnCount` can include cleared positions until reload. Use `actualCellCount` and `actualColumnCount` for populated counts. ExcelTS keeps unused rows sparse. A plain column at the default width of 9 can lose its explicit width on reload.
- Copy a sparse row with `sheet.getRow(5).model = sheet.getRow(2).model`. [Cell and row models](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#cell-and-row-models) are detached snapshots. When assigning `cell.model` or `row.model`, use an A1 string or an ExcelJS `Address` with matching row, column and both address strings. A comment can be a direct `Comment` or a note wrapper. Snapshots always contain A1 strings and wrap notes. Give the first cell of a row an explicit address. A later cell with an omitted, null or empty address follows the preceding ordinary cell. Supply an explicit address to leave a gap. ExcelTS writes explicit coordinates on export. A standalone row snapshot includes merge followers and any blank positions left by unmerge. Assigning it to a fresh row copies the blanks and skips the linked followers. Use the worksheet model to copy a merge. Unmerge affected rows before replacing them.
- Use `const area = sheet.dimensions` to get an [editable range snapshot](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#editable-dimensions). Calling `area.expandToAddress('F12')` changes only that snapshot. Its `area.model` tracks edits. An empty sheet has four zero bounds even though `area.range` displays `A1:A1`.
- `book.xlsx.workbook` and `book.csv.workbook` return the owning workbook. These links are read-only and excluded from JSON. Use the worksheet returned by `await book.csv.read(source)`. The legacy `book.csv.worksheet` field stays null.
- Merged followers count toward row and worksheet metrics even when the master is blank. `row.dimensions` returns `{ min, max }` or `null`, matching ExcelJS at runtime. Its 4.4.0 declaration says `number`. Row, column and worksheet value arrays repeat the master without allocating cell handles. Default iteration visits merged followers in order and creates handles as it goes. `sheet.eachRow` and `column.eachCell` allow 5 million merged followers per sheet by default. Set `{ maxMergedCells }` to change the limit. Callbacks can populate gaps ahead of the current position through the original last index. Entries added beyond that index wait for the next walk. Merging or unmerging cells during a callback updates the remaining positions within that bound. Worksheet and column walks recheck the follower limit after a merge change, before allocating more rows.
- `sheet.getSheetValues()` returns one-based sparse arrays. In a blank merge, the master is a hole and the other positions contain `null`. The default worksheet snapshot budget is 5 million field positions counted through the last merged follower on each affected row. Pass `{ maxMergedCells: 20_000_000 }` to raise it or request a single row or column with `.values`.
- An empty color object such as `cell.font = { color: {} }` selects automatic color. ExcelTS reads this back as `{ auto: true }`. ExcelJS 4.4.0 omits the color on read. When a color has both `argb` and `theme`, the file uses the RGB value. Delete `argb` before saving to use the theme.
- Colors accept six RGB digits or eight ARGB digits. ExcelTS expands `{ argb: 'F08080' }` to `{ argb: 'FFF08080' }` on export and import and preserves an explicit alpha byte. A directly assigned object keeps its original spelling.
- To edit an existing gradient, narrow `cell.fill` to `type === 'gradient'` and use `fill.stops.splice(1, 0, { position: 0.5, color: { argb: 'FF112233' } })` between its end colors. A shared fill changes everywhere it is used. If you supplied a frozen array, replace the fill with a copy before editing.
- For a path gradient, set `center: { left: 0.2, top: 0.3, right: 0, bottom: 0.55 }` to control all four edges. Values range from 0 to 1. When assigning a style, omitted right and bottom edges mirror left and top.
- Set `row.style.font` or `column.style.numFmt` to change defaults for new cells. Use `row.font` or `column.numFmt` to update existing cells too. Column setters also style blank cells in populated rows. They skip otherwise empty rows. New cells inherit the row default when both defaults specify the same field.
- Assigning `cell.font = font` or `cell.style.font = font` shares the font object. Changing `font.size` updates every cell sharing it until export or streaming row commit. Use `cell.font = { ...cell.font, bold: true }` for a separate font. Copy the color too if you plan to edit it. Alignment, protection, borders and fills also share directly assigned objects, including gradient stops. ExcelTS checks later edits again when capturing models or writing rows.
- Copy a row, worksheet or workbook with `target.model = structuredClone(source.model)` to keep shared cell styles linked within that copy. Edits stay separate from the source. Copy the entire workbook at once to keep links across worksheets. Separate assignments and JSON copies lose links between the copied objects. Distinct cell styles can also share a font, fill, border, alignment or protection object. A model copy preserves those links. Replacing one field detaches that component. Column styles can share the same objects as cells. A restored row gets its own style copy, even when the captured row and cell shared one. A color can stay linked across different fonts, fills and borders. Two borders can also share one edge. Gradients can share a stop array, individual stops or a path center. Inserting a stop changes every fill using the same array. Editing one stop also reaches other arrays that contain it. Copies can lose style links to merged followers that were never accessed.
- Use `cell.numFmt = ''` to clear a number format. The live style and model keep the empty string. After XLSX reload, ordinary numbers have no format and dates use `mm-dd-yy`. Setting `row.numFmt` to an empty string clears allocated cells in that row. A column setter visits rows with values. New cells inherit the first nonempty format from the row or column.
- On XLSX import, a numeric cell with a missing or zero style index keeps its number even in a date-formatted column. New cells still inherit row and column defaults. With `styles: 'cache'`, the streaming reader follows ExcelJS and applies row defaults to unstyled numbers. An unstyled formula cache stays numeric.
- Assigning `cell.style = shared` keeps the original object. A change to `shared.numFmt` affects every cell using it. After XLSX import, cells with the same nondefault style index also share an object. Two different formats can also share a font, fill or border if both refer to the same XLSX component. Setting a field such as `cell.font` or `cell.numFmt` changes only that cell or its merge. Editing `cell.style` or an object inside it, as in `cell.font.bold = true`, changes every cell that shares it. Assign `structuredClone(cell.style)` first to edit an independent copy. A merge shares the style present at merge time. Assigning a new style to one merged cell detaches its formatting while preserving the value link. Use `mergeCellsWithoutStyle` to keep all formatting independent from the outset. Supported options include fonts, borders, patterns, gradients, alignment, number formats and cell protection flags. Standalone [workbook themes](https://github.com/TheGU/excelts/blob/main/docs/READER.md#workbook-themes) survive edits. Document exports use the Office theme by default. Use `workbook.clearThemes()` to reset a custom theme to that default. Custom palettes, named cell styles and quote prefixes survive a document load and save. There is no API to create a named style. A cell copied to a workbook that lacks its named style takes Normal. A loaded format also reports the default font, fill and border of the file, and formats that use them share these objects. See [style coverage](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#extended-styles).
- Set `cell.numFmt = '##0.0E+0'` for built-in scientific notation. ExcelTS uses the ExcelJS spellings for built-in formats, including the quoted hour in `m/d/yy "h":mm` (ID 22). The unquoted version is a custom format. Other readers may display the same built-in ID with different spacing or quotes.
- Imported currency and accounting formats with IDs 5–8 and 41–44 depend on the spreadsheet application's locale. Their `numFmt` reads as `undefined`. ExcelTS keeps the original ID when you edit a value or font and save the workbook. Assigning `cell.numFmt`, including an explicit `undefined`, or replacing the whole style discards that ID. Detached cell, row and worksheet column models carry the ID in `style.numFmtId`. Copy the model to preserve these and other regional IDs. Copying only the live style omits the ID. To clear it in a model, delete `style.numFmtId`. Setting `style.numFmt` overrides the ID, including an explicit `undefined` on direct assignment. JSON omits undefined properties.
- The same preservation applies to regional built-ins 27–36, 50–62, 67–70 and 81. IDs 27–36 and 50–58 are East Asian dates, and their cells load as dates. The others stay numbers, as all of them do in ExcelJS.
- `workbook.defaultFont` reads or sets the font of cells without a format. A new workbook uses Calibri 11, and a loaded one keeps the font of the file. Assign `undefined` to return to Calibri 11.
- Custom number formats use the same OOXML escape handling as conditional formats. Text such as `_x0041_` in a format you assign stays literal after save and reload. When reading an existing file, the XML sequence `_x0041_` means `A`, and `_x005F_x0041_` means the literal sequence.
- To store a time without a date, set `cell.value = 0.5` and `cell.numFmt = 'hh:mm:ss'` for noon. With styles enabled, reading the file gives a UTC Date on December 30, 1899 in a 1900 workbook or January 1, 1904 in a 1904 workbook. Use UTC methods to read the clock. An unformatted fraction stays numeric.
- Dates use the UTC instant. Set `book.properties.date1904 = true` or assign `book.properties = { date1904: true }` for a 1904 workbook. Set the calendar before creating streaming worksheets. ExcelTS honors this setting on both writers and rejects a change that would shift dates during commit. ExcelJS 4.4.0 ignores this setting on the streaming writer. Loading a workbook replaces the properties object. In the 1900 system, February 28 maps to 59 and March 1 maps to 61. Use a numeric value of 60 with a date format for Excel’s fictitious leap day.
- Reading `cell.value` for formulas, shared formulas and hyperlinks returns a fresh copy. Assign the edited copy back to the cell to apply the changes. An error object is shared, including one in `cell.result`. Editing its `error` code affects every cell that uses that object. A row, worksheet or workbook model copy preserves these links inside the copy. Reloading an XLSX file gives each cell its own error object.
- Assigning the same `Date` to a cell, a formula result and a date validation limit links their edits. Calling `cell.value.setUTCFullYear(2025)` changes all three. Assign `new Date(original)` for an independent value. Model copies preserve the links within the copy. A committed streaming row keeps the date it had at commit time.
- ExcelTS accepts dates from another browser window or Node VM, including dates copied by a host `structuredClone`. ExcelJS 4.4.0 can write those values as quoted text or reject a formula result. Pass a date constructed in the same context when writing with ExcelJS.
- When you copy a live ExcelJS model after saving it, manually linked formulas can still gain followers. ExcelTS derives their range from the links each time it writes XLSX. Reloading the file gives the group a fixed `ref` instead.
- An explicit expression takes priority over a shared link. For example, `{ sharedFormula: 'B1', formula: 'Z1+9', result: 4 }` keeps both fields in memory and reports `FormulaType.Master`. XLSX stores the expression and drops the redundant link. Omit `formula` when the cell should follow the original master.
- To mark a cache as explicitly empty, assign `cell.value = { formula: 'A1', result: null }`. Both `cell.result` and `cell.model.result` are then null. The public `cell.value` copy omits this field. Copying that value, moving the row or reloading XLSX leaves the result undefined. Zero and false remain cached values.
- Only use trusted input in formula objects. A leading equals sign is optional. ExcelTS writes an optional cached result and requests recalculation on open by default. Set `book.calcProperties.fullCalcOnLoad = false` to disable the request. It does not evaluate formulas or update the cache when inputs change. Readers without calculation support depend on that cache.
- Set `dynamic: true` on an array formula to make it spill, for example `cell.value = { formula: 'FILTER(A2:A9,B2:B9>0)', shareType: 'array', ref: 'D2:D9', dynamic: true, result: 1 }`. The flag is not part of ExcelJS. The parameters of `LET` and `LAMBDA` are marked in the file as Excel requires, except optional ones in brackets such as `[rate]`.
- `fillFormula` accepts a row-major list, a matrix or a callback receiving one-based worksheet coordinates. Local A1 ranges accept corners in either order. ExcelTS stores the top-left corner first. Callbacks run synchronously in row order and can read earlier results. Commit streaming rows after the fill returns. Supply one array per target row when using a matrix. Short rows leave missing caches empty. Shared followers translate A1 references, including whole rows and columns. In the ExcelTS streaming writer a pending row can still read its translated formula after the master row commits. ExcelTS preserves Unicode names, sheet names in 3D references and escaped brackets in table headers. For whole rows and columns, write the range without spaces around the colon. These [formula translation rules](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#formula-groups) can change the follower text reported by ExcelJS. Array followers hold ordinary cached values. Filling a range allocates cells throughout it.
- A hyperlink label can be a string, finite number, boolean, Date, Excel error or rich text. For example, `cell.value = { text: 0, hyperlink: '#Orders!A1' }` keeps the cell numeric in XLSX. Use a type such as `CellHyperlinkValue<number>`, `CellHyperlinkValue<Date>` or `CellHyperlinkValue<CellRichTextValue>` for a typed label. The default is a string. Read the original label from `cell.value.text` after narrowing the value to a hyperlink. Both `cell.text` and `cell.html` return strings. CSV exports the destination. For a blank label, supply `text: ''`. The document reader uses this same representation for a link on an explicit blank cell. It skips links with missing source cells.
- A hyperlink target can be any nonempty string without XML control characters, such as a web address, a `mailto:` link or a file path. A target starting with `#` points into the workbook, for example `#'Sales 2025'!A1` or `#Item.Price`. Use `#Orders!C:E` or `#$1:$3` to link to whole columns or rows. A cell address such as `Orders!A1` without `#` also points into the workbook. Any text after `#` is stored as written, including a sheet-qualified name such as `#Orders!Item.Price`. Names can be defined later. Verify the destination exists before distributing a report. Use two apostrophes for a literal apostrophe in a quoted sheet name. A plain string never creates a formula or a hyperlink.
- A cell can hold a formula and a link, for example `cell.value = { formula: 'B1*2', result: 6, hyperlink: 'https://example.org' }`. Its type is Hyperlink and its `text` always repeats the result.
- **Link targets from a workbook are untrusted text.** A target can be a `javascript:` URL. An application that renders targets as HTML links must check the scheme itself.
- Assigning `sheet.model` while `sheet.eachRow` or `column.eachCell` is running leaves the default walk on the original rows. A new walk sees the replacement. With `includeEmpty: true`, each remaining row comes from the current model through the original last row.
- During `row.eachCell`, a call to `row.splice` or `sheet.spliceColumns` changes which cells the callback sees next. The walk stops at the original last column. Cells shifted beyond it are available on the next walk.
- You can pass an imported `unknown[]` to `sheet.addRow` or `sheet.insertRow`. Pass a batch of rows to `addRows` or `insertRows`. Each row should be an array or an object using the configured column keys. ExcelTS checks cell values before publishing the batch. A string beginning with `=` stays text. Only accept formula objects from trusted sources.
- Use `left.equivalentTo(right)` to compare widths, visibility, outline levels and styles. Header text and column keys can differ. The order of font properties does not matter. The order of gradient stops does. `column.toString()` omits `headers` for an empty header list and returns `{"headers":[null]}` for a new column.
- Opening `sheet.getCell('D2')` exposes four entries in `sheet.columns`, even if D2 stays blank. A miss with `findCell` leaves the list alone. The same read-only list grows as cells are created. You can edit its individual columns. Assigning `sheet.columns` replaces the list. ExcelTS returns an empty list on a new worksheet. ExcelJS 4.4.0 initially returns `null`.
- After a splice, `sheet.columns.length` can include blank handles past `sheet.lastColumn`. With values in A, B and C, inserting a column before B can leave five handles and four populated columns. Use `sheet.actualColumnCount` to count columns containing values. ExcelTS caps spare handles at XFD.
- A column handle stays at its original position after `spliceColumns`. If B has the declared key `price` and a separate alias `cost`, inserting a column before B moves `price` to C. `cost` still selects B. A row such as `{ price: 7, cost: 9 }` then writes 9 to B and 7 to C.
- For compact formatting ranges, use `const Column = sheet.getColumn(1).constructor` and `Column.toModel(sheet.columns)`. `Column.fromModel(sheet, ranges)` returns new handles, fills gaps and leaves both the sheet and the input order intact. Use the worksheet model to preserve headers and keys.
- When `sheet.spliceColumns(2, 1, ['New'])` replaces B, the existing column keeps its visibility and worksheet key lookups. Its header metadata, declared key, width, outline and style reset. You can keep using the previous key for object rows or remove it with `sheet.deleteColumnKey(key)`.
- Use `row.splice(start, count, ...cells)` with an imported `unknown[]` or spread an `unknown[][]` into `sheet.spliceRows` and `sheet.spliceColumns`. ExcelTS validates inserted values before committing the edit. A column insertion preserves `false`, `0` and `''` and can extend the sheet with new rows. ExcelJS 4.4.0 clears those values and ignores rows past the current end.
- `insertRow`, `insertRows`, `duplicateRow`, `spliceRows`, `spliceColumns` and `row.splice` use one-based positions. Use `i` to inherit the preceding row's style or `o` to copy the original row's style on insertion. Append `+` to include formatted blanks. **`duplicateRow(2)` overwrites row 3** with one copy of row 2. Use `duplicateRow(2, 1, true)` to insert the copy and move later rows down. The default follows the ExcelJS 4.4.0 runtime. Its README lists insertion as the default. The copies have independent values and share the original row and cell styles. Setting a field such as `cell.font` changes one copy. Editing `cell.style` or an object inside it changes them all. Each copy of a horizontal shared or array formula group gets its own range. The expression and cached values stay the same. Copying a row of a multi-row shared group adds the copy to it. For example, copying row 4 twice in `C3:E4` keeps the master at C3 and expands its range to `C3:E6`. The new formulas translate relative references and keep the source results until recalculation. An array group refuses such a copy. Inserting a copy inside a taller merge extends the merge. Other copies of merged cells are unmerged. When you splice whole rows above a merge or whole columns to its left, the rectangle and its title move together by the net change in size. Within one row, `row.splice` can also move a horizontal merge. It leaves workbook names at their original coordinates. Deleting or replacing every row or every column of a merge removes it. For example, after `sheet.mergeCells('C3:D4')`, `sheet.spliceRows(3, 2)` removes the entire merge. Deleting only row 3 leaves the title in a merge of `C3:D3`. Row and column splices keep existing style references as cells move. A row handle keeps its number, so get rows and cells again to follow moved content. Review [reference movement and restrictions](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#grid-editing) before editing.
- On a data bar, `color` sets the standard fill. Set `negativeBarColorSameAsPositive: false` and `negativeFillColor: { argb: 'FFCC0000' }` to distinguish negative values. Custom icon sets take an `icons` array with one entry per threshold. Use `{ iconSet: 'NoIcons' }` to hide a position.
- Set `cell.value = {text: 'Price', hyperlink: '#Item.Price', tooltip: 'View price'}` to link to a workbook name. ExcelTS preserves tabs and line breaks in tooltips. ExcelJS can lose tooltips during streaming export or import.
- Pass `{ linkStyle: true }` to `write`, `writeFile`, `writeBuffer` or the streaming `WorkbookWriter` to give links the usual blue, underlined look. Each linked cell without a `font` of its own is written with the built-in Hyperlink cell style. It keeps its fill, border, number format, alignment and protection. The cell in memory does not change. A file that already has a Hyperlink style uses that one. A loaded cell with any other format already has a `font`, so set `cell.font = undefined` to restyle it. `useStyles: false` writes no style.
- Set `sheet.properties.outlineProperties = {summaryBelow: false, summaryRight: false}` for summaries above rows and to the left of columns. Each flag defaults to true when omitted in JavaScript. Grouped blank rows survive export.
- The ExcelJS README name `3TrafficLights` is accepted on an icon set rule. ExcelTS writes and reloads it as `3TrafficLights1`. Use the standard spelling for TypeScript shared with ExcelJS. When migrating color scales with formula thresholds, load the original workbook directly. ExcelJS 4.4.0 can replace the formula with `NaN` on re-export.
- When editing a loaded `containsText` or `timePeriod` rule, the saved formula takes precedence. To regenerate it after moving the range or changing the criterion, set the desired `text` or `timePeriod` and use `delete rule.formulae`. Keep custom formulas if you want their original behavior. Generated text searches must fit the 8,192-character formula limit after doubling quotes and inserting the starting cell.
- `sheet.removeConditionalFormatting(0)` removes the first group. A callback **keeps** groups for which it returns a truthy value. For example, `sheet.removeConditionalFormatting((group, index, groups) => index === groups.length - 1)` keeps only the last group. Pass `null` or omit the argument to clear all groups.
- For conditional formatting, `formulae: [false]` and `formulae: [true]` work in expression and cell comparison rules. Models retain the booleans. Both ExcelJS and ExcelTS return formula text such as `['false']` after an XLSX round trip.
- Use `sheet.addConditionalFormatting({ref: 'C2:C100', rules: [{type: 'cellIs', operator: 'lessThan', formulae: [0], style: {font: {color: {argb: 'FFCC0000'}}}}]})` to highlight negative values. Edit ranges, formulas and styles in `sheet.conditionalFormattings` before export. Rules loaded from the same differential format ID share style edits. A workbook model copy preserves links between conditional rules on different sheets, including shared formulas, styles and thresholds. Separate worksheet copies are independent. Links between a rule and a cell or column also survive a model copy. If they share only a color, changing the color affects both, while changing the font weight affects only the edited font. A row's own style is independent after restore. Export validates the current groups and assigns missing priorities to writable rules. Omitted priorities follow explicit ones unless they would exceed 2147483647. In that case they take the lowest unused positive numbers and may run first. See [supported rules](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#conditional-formatting).
- Use `await sheet.protect(password, {sort: true})` to restrict editing and `sheet.unprotect()` to remove the restriction. Passwords require Web Crypto. Writers wait for a `protect` call that is still hashing. Await it to catch invalid settings. Invalid settings do not cancel an earlier valid request. [Worksheet protection](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#worksheet-protection) leaves the file readable.
- Use `await workbook.protect('secret')` to block adding, deleting, renaming and moving sheets in a spreadsheet application, and `workbook.unprotect()` to remove the block. Pass `{ lockWindows: true }` to keep the window layout too. `workbook.workbookProtection` returns the stored record. Both XLSX writers wait for a password that is still hashing. [Workbook protection](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#workbook-protection) leaves the file readable.
- Set `sheet.ignoredErrors = [{ ref: 'A2:A500', numberStoredAsText: true }]` to hide the green error marks of a spreadsheet application. A `ref` holds one range, or several separated by spaces. The flags are those of the file: `evalError`, `twoDigitTextYear`, `numberStoredAsText`, `formula`, `formulaRange`, `unlockedFormula`, `emptyCellReference`, `listDataValidation` and `calculatedColumn`. ExcelTS keeps them on load. Row and column edits move the ranges only with [`adjustReferences`](#moving-references-with-rows-and-columns).
- `Anchor.asInstance(position)` converts standalone coordinates and preserves an existing anchor, `null` or `undefined`. ExcelJS 4.4.0 treats a plain position as a worksheet and returns an anchor at the origin.
- Use `new Anchor()` for the origin or `new Anchor({ col: 1.5, row: 2.25 })` for a fixed position using default cell sizes. Pass the sheet first to use its column widths and row heights. Assign `anchor.worksheet = scaleSheet` to use an ExcelTS or ExcelJS worksheet for fractional edits. The `AnchorWorksheet` type exposes the common sizing methods. Keep the source worksheet handle for other operations. This keeps the native offsets and the picture’s original sheet. Assign `undefined` to return to default sizes. To move a placed image, set `sheet.getImages()[0].range.tl.col = 1.5` or edit the corresponding row. Coordinates start at zero. For two-cell placements the bottom-right corner must be below and to the right of the top-left corner when saving.
- Get a placement with `const picture = sheet.getImages()[0]`. Its `worksheet` is the owning sheet. Read `picture.model` for a copy of its native coordinates, dimensions and link. Assign a complete model to replace the placement, for example `picture.model = { ...picture.model, range: 'D3:F6' }`. The image ID must be registered with that workbook. Anchor `colWidth` and `rowHeight` report the current scale used to convert fractional coordinates to native offsets.
- To extract a picture after loading an XLSX file, pass the placement's `imageId` to `workbook.getImage(id)`. The result includes the image bytes, extension, filename stem and zero-based index. `workbook.media[id]` and `getImage(id)` return the same editable registration. Registration shares the supplied bytes. Pass a copy if you plan to reuse the buffer. Keep exactly one source per image. Only registrations created with a filename can read a local file. Workbook model copies preserve sharing between registrations that use the same buffer object. Editing those bytes in the copy leaves the original untouched. Separate views are copied independently, and export generates fresh part names.
- A worksheet can display one background. If you call `addBackgroundImage` more than once, the document getter returns the first ID and the exported file uses the last image. The streaming writer returns the latest ID.
- Register a picture with `const id = workbook.addImage({ extension: 'png', buffer: bytes })`, then use `sheet.addImage(id, 'A1:C5')` or `sheet.addBackgroundImage(id)`. For a clickable picture, pass `{tl: {col: 0, row: 0}, ext: {width: 500, height: 200}, hyperlinks: {hyperlink: "https://example.org", tooltip: "Report"}}` as the second argument to `sheet.addImage`. Edit `range.hyperlinks` and `range.ext` through `sheet.getImages()` before export. Placements that share these objects share edits. Copying a worksheet or workbook through its model keeps those links inside the copy, with independent positions for each picture. After an XLSX round trip, each picture has its own size and link. See [image sources and placement](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#images).
- Turn a picture with `rotation`, in degrees clockwise, and describe it for screen readers with `altText`, as in `sheet.addImage(id, {tl: {col: 0, row: 0}, ext: {width: 200, height: 100}, rotation: 90, altText: 'Company logo'})`. Change either through `picture.range`, and set it to `undefined` to remove it. `tl`, `br` and `ext` describe the area the picture covers after the nearest quarter turn, as Excel stores it. From 45 up to 135 degrees, and from 225 up to 315, that area is as wide as the upright picture is tall. So the example above shows a picture 100 wide and 200 high before it is turned. `sheet.removeImage(picture)` removes a placement from `getImages()` and returns `false` if the sheet does not hold it. The registered image stays in the workbook.
- Set `cell.note = 'Check source'` or assign a [rich note](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#cell-notes). A rich note keeps the supplied object when its margins use ordinary numbers. ExcelTS also accepts the boxed numbers allowed by ExcelJS’s `Number[]` declaration. For those inputs, it creates an editable copy with primitive numbers. You can edit individual runs, fonts, margins and protection flags. Assigning the same note to two cells shares those edits. ExcelTS validates the note on assignment and checks live changes when taking a model, exporting or committing a streaming row. Set `cell.note = undefined` to remove it.
- Set `cell.note = { texts: [] }` to create a note you can fill later. Clearing the run list keeps the note and its settings. An empty string reloads as a string.
- A single plain note with default settings reloads as a string. ExcelTS keeps an object if it carries nondefault margins, protection or placement, including custom inset values in automatic mode. ExcelJS 4.4.0 can discard those settings when reading one plain run. Check `typeof cell.note` before editing the text.
- To keep a custom note box in a fixed position, set `cell.note.anchor` on a rich note to a string such as `'1, 34, 2, 9, 4, 51, 8, 4'`. Each corner gives the zero-based column, horizontal offset, zero-based row and vertical offset. Delete the field to restore automatic placement. ExcelTS keeps custom rectangles through XLSX saves. ExcelJS 4.4.0 resets them on save.
- To size a note box to its text, set `autoSize`, as in `cell.note = { texts: [{ text: 'A longer explanation' }], autoSize: true }`. Excel does not resize a box when it opens a file, so ExcelTS estimates the size from the text, the run font sizes and bold, and the sheet's column widths and row heights. Font names are ignored, so the box can be somewhat larger than needed. Lines wrap at about 300 pixels. The file also turns on Excel's automatic size. An explicit `anchor` keeps its rectangle.
- Insert or delete whole rows above a table or columns to its left to move the table with its filter. For example, `sheet.insertRow(1, ['Report'])` adds a title above a table starting at A1. Commit pending changes to `table.ref` first. Rows inserted or deleted between the header and totals rows resize the table. Use table methods to edit its columns.
- Deleting or replacing all rows or all columns of a table with a worksheet splice removes its definition too. For a table covering C3:D6, `sheet.spliceRows(3, 4)` removes it and shifts later rows up. Commit pending table edits first. The old table handle becomes detached. Check formulas that reference the removed table because their text stays unchanged. To remove just the definition and keep the cells, use `sheet.removeTable(name)`.
- Whole row and column edits before a shared or array formula group move the group and its cached values together. ExcelTS leaves the source expression unchanged. Review references to any inputs that also moved. To remove a whole group at C3:D4, use `sheet.spliceRows(3, 2)` or `sheet.spliceColumns(3, 2)`. Both operations remove the formulas and cached results. Within one row, `row.splice` can move or remove a horizontal group. An edit that cuts a shared group keeps every remaining expression and cached result. Cells that lose their master become ordinary formulas. An array group refuses a partial edit, as in Excel.
- Replacing the same number of rows, columns or cells before a merge, table or grouped formula leaves that range in place. Merges grow and shrink with an edit. If the first row or column of a merge is deleted, its value moves to the new first cell. A value that would land inside a merge throws. Row handles stay at their position, as in ExcelJS. Get cells again after an edit, because writing to a displaced cell throws. See [grid editing](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#grid-editing).
- After `sheet.mergeCells('B2:D4')`, `sheet.findCell('C3')` returns the same cell as `sheet.getCell('C3')`. Editing it updates B2. The row and cell handles are created on demand. Use small slices with `findRows` on tall merges. These lookups also work on uncommitted ExcelTS writer rows. ExcelJS 4.4.0 lacks writer `findRows` and can miss a merged cell in writer `findCell`.
- After `sheet.unMergeCells('G1:J2')`, the former followers are addressable blanks. With a value in G1, `sheet.columnCount` is 10 and `sheet.actualColumnCount` is 1. ExcelTS keeps these positions as ranges in worksheet and workbook models. Document XLSX export writes one row marker per affected row. Empty markers survive the first load and disappear on a second save. Read a few rows at a time with `findRows` when the former merge was very tall.
- Document XLSX output includes formatting on untouched merge followers and inherited formats after unmerge. To bound generated XML, `writeBuffer`, `write` and `writeFile` accept `maxImplicitStyleCells` (5 million per workbook by default). It counts styled cells generated from ranges without stored cell handles. Exceeding it raises a `RangeError`. For trusted large reports you can raise this limit or use `useStyles: false` to omit formatting. In the Node streaming writer, set `useStyles: true` and pass the same limit to the constructor. Each commit counts only the new rows it writes.
- ExcelTS preserves styles on untouched followers when copying a workbook or worksheet via `.model`. The optional `sharedMergeStyles` list holds one style reference per shared merge. Use XLSX to transfer formatted merges to ExcelJS 4.4.0. Its model setters can discard follower formatting even when reading its own models.
- Row and column style setters affect shared merges even before a follower is read. For example, setting `sheet.getRow(3).font = { bold: true }` after merging B2:D4 makes the shared group bold. Other cells with the same format keep it. A cell with its own replacement style receives the change only if it lies in row 3. When the master holds a date or a formula with a cached date, styled XLSX exports apply the automatic date format to followers that share its style. Replacing the whole style on one cell detaches it.
- Merge with `sheet.mergeCells('A1:C1')`. The top-left cell owns the value and style. Merge and unmerge accept corners in either order. Sheet names in the input leave the operation on the current worksheet. Use `sheet.mergeCellsWithoutStyle('A1', 'C1')` to keep independent cell formatting until unmerge. As in ExcelJS, merging replaces the values of the other cells and, with `mergeCells`, their styles. Notes stay. Unmerging leaves those cells blank with the current row and column defaults. Overlapping merges are rejected. Use `sheet.unMergeCells('A1')` before replacing a merged row.

To put a picture inside a cell, assign the ID of a registered picture as the value.

```ts
sheet.getCell('A1').value = { image: { imageId: logo, altText: 'Company logo' } };
sheet.getCell('A1').value; // { error: '#VALUE!', image: { imageId: 0, altText: 'Company logo' } }
```

The picture moves and copies with the cell, without a drawing anchor. Excel stores such a cell as the error `#VALUE!` with a link to the picture, so `cell.type` is `ValueType.Error` and CSV output is `#VALUE!`. Applications without pictures in cells show that error. `altText` is optional. A loaded cell with a link to another page has the picture as the `text` of the link. If you copy a loaded picture cell to another workbook, the picture stays only if that workbook has the same picture under the same ID. Otherwise the cell gets the plain error, as in ExcelJS. The same applies to loaded header and footer pictures. The streaming reader returns the error without the picture. Other rich values, such as stock or geography data and web images, read as their error.

### Sorting rows

```js
sheet.sortRows('A2:D100', 'B');
sheet.sortRows('A2:D100', [{ column: 'B', descending: true }, 'C'], { caseSensitive: true });
```

`sortRows` sorts the rows of a range as Excel's Sort does. Leave the header row out of the range. A key is a column letter, a number or a column key. You can pass up to 64 keys.

- **Order.** Numbers and dates come first, then text, `false`, `true` and errors. `descending` reverses this. Blank cells are always last, and rows with equal keys keep their order. A formula sorts by its cached result. A formula without one in a key column is an error.
- **What moves.** Only the cells inside the range move, with their values, formats, notes and links. Row heights, validation rules, conditional formats, pictures and defined names stay. Cells in hidden rows also stay, as in Excel.
- **Formulas.** Relative references of a moved formula follow its new row. In `B5*$F$1`, `B5` changes and `$F$1` does not. As in Excel, references with a sheet name stay unchanged, even if they name the same sheet. In a formula such as `Sales!B5*2` on the sheet Sales, remove `Sales!` before you sort. Formulas that point at a sorted cell still point at the same address. ExcelTS does not calculate, so results that depend on the order of rows change when Excel opens the file.
- **Tables.** You can sort all data rows of a table or some of them. The range must cover every table column and leave out the header and totals rows. Commit pending table changes first.
- **Refused ranges.** Merged cells, array formulas, dynamic arrays and committed streaming rows cannot take part. The same applies to a formula whose reference would leave the worksheet. The error names the cell, and nothing has changed.

Text ignores case, or puts lower case first with `caseSensitive`. Apostrophes and hyphens do not count, unless two texts differ only by hyphens. Accents count. The order does not depend on the language of the computer. It can differ from Excel in these ways:

- Punctuation comes before digits. Excel puts digits first.
- Language rules do not apply. For example, `ä` is always next to `a`, and Chinese characters follow their character codes.
- Excel leaves cell borders in place when it sorts. ExcelTS moves the whole format.
- Excel keeps the detail rows of an outline together. ExcelTS sorts each row alone.

### Moving references with rows and columns

As in ExcelJS, inserting or deleting rows and columns moves the cells but not the references to them. Set `workbook.adjustReferences` to move the references as well, as Excel does:

```js
const workbook = new ExcelTS.Workbook();
workbook.adjustReferences = true;
const sheet = workbook.addWorksheet('Sales');
sheet.addRows([[10], [20], [30]]);
sheet.getCell('A4').value = { formula: 'SUM(A1:A3)' };
sheet.insertRow(2, [15]);
sheet.getCell('A5').formula; // 'SUM(A1:A4)'
```

The setting is off by default. It belongs to the open workbook, so files and models do not carry it. It applies to `insertRow`, `insertRows`, `spliceRows`, `spliceColumns` and `duplicateRow` with insertion.

- **In every sheet.** The references in cell formulas, conditional formats, validation rules, table columns, defined names, charts, the sources of pivot tables, and loaded shapes that show the text of a cell.
- **On the edited sheet.** The ranges of conditional formats, validation rules, the filter, print areas and titles, page breaks and `ignoredErrors`. Pictures, charts and shapes follow their `editAs` mode, and so do notes with an `anchor`. A pivot table moves together with its filters but keeps its size.
- **Deleted cells.** A reference whose cells are all deleted becomes `#REF!`. A rule, name, filter or pivot table without any cell left is removed. A picture, chart or shape stays, even if nothing of its height or width is left.
- **Charts.** A chart that you added cannot name deleted cells. It leaves out a series whose values are deleted, and also deleted names, categories and titles. Without any series left, the chart is removed. A chart of a loaded file keeps all of its series and has `#REF!` in place of the deleted cells.
- **Pivot tables.** If the whole source is deleted, the pivot table keeps its former source range. One that you added also does so if only the header row is left.
- **Your objects.** Those from `getCharts`, `getShapes` and `getPivotTables` stay valid. A chart gets new `options`, and a pivot table a new `ref` and `source`.
- **Replaced rows.** `spliceRows(5, 2, row)` replaces row 5 and deletes row 6. References to row 5 stay.
- **New values.** ExcelTS takes them as they are. Write their formulas for the sheet after the edit. A row below the last one of a range does not join the range.
- **Rules.** Each cell of a rule keeps its own references. If the formulas of its cells no longer fit one text, the rule splits into several with the same settings. A rule with many relative references can split into many parts, but never into more than it has rows or columns. This follows from the file format and was not checked in Excel. A changed rule is a new object, so read `sheet.conditionalFormattings` and `sheet.dataValidations` again after the edit.

These stay as they are: link targets such as `#Sales!A5`, references over several sheets such as `Jan:Dec!A1`, text in quotes, and loaded charts that have a workbook of their own inside. `row.splice` and the row methods of a table do not move references. The streaming writer does not have the setting, since it cannot change rows that it has already written.

A loaded chart keeps the values that it last showed until Excel reads the cells again.

In random edits LibreOffice moves formulas, names, ranges, pictures, charts, shapes and pivot tables to the same places. It differs in two ways: a series keeps its former cells when all of them are deleted, and a chart gets its former size again when its data moves. How rules split was not compared. Desktop Excel was not available.

## Names and validation

```js
sheet.getCell('B2').name = 'FirstUser';
book.definedNames.add('Users!$B$2:$B$3', 'UserNames');
sheet.dataValidations.add('A2:A100', {
  type: 'whole',
  operator: 'greaterThan',
  formulae: [0],
  showErrorMessage: true,
  error: 'Choose a positive ID',
});
```

For time limits, use `cell.dataValidation = { type: 'time', formulae: [0.25, 0.75] }` for 06:00 through 18:00. ExcelJS 4.4.0 supports this rule at runtime but omits it from its declarations. Both readers return the limits as strings after XLSX reload, including fractional days, references and expressions such as `TIME(10,0,0)`. A missing operator defaults to `between` on reload.

To show a prompt without restricting input, assign `cell.dataValidation = { type: 'any', showInputMessage: true, prompt: 'Enter a name' }`. ExcelJS 4.4.0 also returns `{ type: 'any' }` for empty validation records it writes after removing a rule. Check `rule.type !== 'any'` before indexing `rule.formulae`. A prompt supplied without a type is copied into an unrestricted rule. Unrestricted rules accept an empty `formulae: []` array. Both readers omit the array after XLSX reload.

Validation rules are editable. For example, changing the first formula to `10` on the rule returned by `sheet.getCell('A2').dataValidation` changes the lower bound for the entire range above. Assign a new rule to a cell to give just that cell a different bound. Cells assigned the same rule share its edits, including changes to dates. A worksheet or workbook model copy keeps shared rules, formula arrays and dates linked within the copy. A rule with relative references that was copied to another cell becomes a separate rule with its own text there. Editing the copy leaves the source unchanged. Frozen inputs are copied. For TypeScript callers, `DataValidation` exposes an editable formula array and `DataValidationInput` accepts read-only arrays. Finish edits before committing a streaming worksheet.

XLSX export groups adjacent cells with equal validation settings into rectangles. After reload, editing a rule through one cell affects the entire rectangle. If an input file lists several areas in a single validation record, edits apply to all of those areas. Export writes separate records for disjoint areas, so they become independent on the next reload. To change one cell, assign it a new rule. ExcelTS keeps explicit ranges sparse and compares date limits by their timestamps. ExcelJS 4.4.0 can replace different adjacent date limits with the first date when saving.

When exchanging 1904 workbooks with ExcelJS 4.4.0, check date validation limits. ExcelJS uses the 1900 calendar for those limits. ExcelTS follows the workbook calendar, so the same limit can appear 1,462 days apart in the two readers. Use the 1900 calendar for consistent limits across both libraries.

The address map at `sheet.dataValidations.model` stays live. Assign a rule to `map.A1` or `map['B2:B10']`. Use uppercase local addresses without dollar signs. For an exact entry, `sheet.dataValidations.remove('A1')` leaves an empty record that reloads as `{ type: 'any' }`. Use `delete map.A1` to omit it from the file. To replace every rule, assign a plain object with nonoverlapping ranges to `sheet.dataValidations.model`. ExcelTS checks the object and builds a new map. Read the property again to edit that map.

Custom and list rules can use `formulae: [true]` or `formulae: [false]`. Both libraries read these back from XLSX as the strings `'true'` and `'false'`. When reading a formula in TypeScript, allow `boolean` or check `rule.type` first. Numeric and date bounds reject booleans.

Validation rules are written for the spreadsheet application. ExcelTS does not evaluate them during assignment. Use `errorStyle: 'stop'`, `'warning'` or `'information'`. The ExcelJS example uses `'error'`. ExcelTS accepts it in memory and writes `'stop'` to XLSX so readers such as openpyxl can open the file.

## Tables

```js
const sales = sheet.addTable({
  name: 'Sales',
  ref: 'G1',
  totalsRow: true,
  columns: [{ name: 'Item' }, { name: 'Units', totalsRowFunction: 'sum' }],
  rows: [['Pen', 3]],
});
sales.addRow(['Ink', 4]);
sales.commit();
```

A table column takes a `width` for the worksheet column below it.

```js
sheet.addTable({
  name: 'Log',
  ref: 'B2',
  columns: [{ name: 'Date', width: 12 }, { name: 'Note' }],
  rows: [[new Date(), 'Start']],
});
```

`addTable` sets the width once. `table.addColumn({ name: 'Total', width: 40 }, values)` and `table.getColumn(0).width = 25` set it on the next `commit()`. After that the width belongs to the worksheet column, so a later `sheet.getColumn(2).width = 30` stays. The table column reads `undefined`, and so do loaded tables. Model copies take the worksheet widths. In a streaming worksheet, add the table before the first row is committed.

Set `style.theme` to `TableStyleLight1` through `TableStyleLight21`, `TableStyleMedium1` through `TableStyleMedium28`, or `TableStyleDark1` through `TableStyleDark11`. Use `null` for no theme. For checked options in TypeScript, use `satisfies TableProperties<CellValue>` to keep literal theme names and check the cell types.

`TableProperties` accepts rows from an `unknown[][]` import. When reading these options, the cell type defaults to `unknown`. Use `TableProperties<CellValue>` to keep the earlier static cell type. `table.addRow` and `table.addColumn` accept imported `unknown[]` values. `table.rows` and captured worksheet models still expose checked cell values.

Tables created with the same mutable `style` object share its theme and display flags. ExcelTS fills in missing defaults on that object. Saving picks up edits to those settings even before `table.commit()`. Copying a worksheet or workbook through its model preserves shared table styles and column formats inside the copy. For example, editing a shared column font in the copy updates the cells that use it while leaving the original workbook alone. Use a separate object per table to keep their appearance independent. ExcelTS makes an editable copy of frozen, sealed or otherwise non-extensible styles.

You can supply a column's `totalsRowResult` before enabling the totals row or choosing its function. ExcelTS retains that value across commits. Only an active formula writes its cached result to the worksheet. Update or clear the cache yourself after changing the data or calculation.

For a table with headers, set `sales.getColumn(0).filters = { values: ['Sales', 'R&D'], blank: true }` and call `sales.commit()` to store a list of choices. This ExcelTS extension keeps the list with its column through inserts and removals. The filter button is controlled separately by `filterButton`. ExcelTS saves row visibility as supplied and does not execute the filter.

ExcelTS preserves calculated column definitions separately from worksheet formulas. To edit one, set `sales.getColumn(1).calculatedColumnFormula` to a formula without the leading equals sign and call `sales.commit()`. The optional `calculatedColumnFormulaIsArray` flag belongs to that definition. Clear both fields to remove it. ExcelTS leaves existing cell formulas, cached results and manual exceptions in place. Supply formulas for new rows yourself. ExcelTS does not calculate results or rewrite structured references after renames.

For the first column, an omitted totals function or `'none'` defaults to the label `Total`. Set `totalsRowLabel` to override it. When you insert a new first column, the automatic label moves to it. Explicit labels stay with their columns. Labels loaded from XLSX count as explicit because the file does not record how they were created. ExcelTS uses Excel's SUBTOTAL codes 107 and 110 for `stdDev` and `var`. ExcelJS 4.4.0 uses 106 and 107, which can produce different results. An unchanged table keeps imported formulas. Committing data or layout changes regenerates built-in totals. Cached results remain caller-supplied.

Use `sheet.tables.Sales` or `sheet.getTable('Sales')` to find the table. The registry is read-only. A renamed table keeps its registration key until you reload the file. A handle from `sales.getColumn(1)` follows its original column after insertions and keeps its original index. Reacquire handles after replacing the draft.

Changing only `sales.displayName` preserves worksheet edits. Saving includes the new label even before commit. The legacy ExcelJS setter `sales.displayNamename` also works. ExcelTS returns the saved label from `displayName`, while ExcelJS 4.4.0 can return the table name instead. If you also change `sales.name`, commit the table to update both names and its built-in totals formulas together. Table names and display names must be unique across the workbook, ignoring case.

ExcelTS saves reusable column formatting in the standard XLSX `dataDxfId` field when styles are enabled. It also reads the `dxfId` spelling used by ExcelJS 4.4.0. After loading, `sales.getColumn(1).style?.numFmt` returns a format string. Saving a new, replaced or removed column format before `commit()` updates the table metadata and leaves existing cell formats alone. A later row insertion and commit reapplies the column format to the grid, including existing rows. ExcelJS 4.4.0 reads the individual cell formats from ExcelTS files but drops the reusable column format.

You can copy an ExcelJS workbook model immediately after `await source.xlsx.writeBuffer()`. For table columns and conditional rules, ExcelTS uses the current `numFmt` string and assigns its own format IDs when saving. This also preserves edits made after the source write.

When ExcelJS has loaded a table from XLSX, its model can provide just a table range and column settings. ExcelTS reconstructs the rows from the worksheet cells when you assign the model. A single model transfer can recover up to 5 million table cells across all sheets, including headers and totals. If ExcelJS omitted the formula for a hidden custom total, supply it before enabling the totals row and committing.

With a three-column table, `table.addRow(['left', , 'right'])` leaves the existing middle cell and its formatting untouched on commit. Use `null` or explicit `undefined` to clear that cell and apply the table column style. Short rows and `[]` leave the remaining cells and their formatting untouched. `addColumn` inserts a blank for each missing value. If its insertion index is past a short row’s end, the new entry goes at that row’s end. Supply full-width rows when the inserted values need to line up in a specific column. ExcelTS rejects excess entries. XLSX stores the resulting cells, so reloading recovers their values and loses the distinction between skipped and written slots.

Table edits use zero-based row and column indices. Creating a table or committing changes to its data, layout or column formatting overwrites destination values. Calling `commit()` with an unchanged draft or only changes to the theme, stripes, column emphasis or filter buttons preserves direct worksheet edits. Those edits do not update the draft, so make further data changes through the table to avoid overwriting them. Column styles replace just the fields you supply. For example, `sales.getColumn(1).style = { font: { bold: true } }` followed by `sales.commit()` preserves the number format. The header, data and total cells share that font. Changing its bold setting updates every cell immediately. Saving picks up changes to `sales.getColumn(1).filterButton` even before commit. An omitted `filterButton` reads as `undefined` on a new table and as `false` after reloading a table with a header. Insert within the current bounds and supply one value per column for a new row or one per data row for a new column. See [table behavior and limits](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#tables).

## Charts

ExcelJS cannot create charts. In ExcelTS, `addChart` takes the settings of the chart and its position on the sheet:

```js
sheet.addChart(
  {
    type: 'column',
    title: 'Sales by month',
    series: [{ name: { ref: 'B1' }, categories: 'A2:A13', values: 'B2:B13' }],
    axes: { category: { title: 'Month' }, value: { title: 'Amount', min: 0, numFmt: '#,##0' } },
  },
  'D2:K20',
);
```

The type is `column`, `bar`, `line`, `area`, `pie`, `doughnut` or `scatter`. The position works as for pictures: a range, two corners, or a corner and a size in pixels, as in `{ tl: { col: 3, row: 1 }, ext: { width: 480, height: 280 } }`.

Each series names its cells, in one row or one column. Without a sheet name, the cells are on the sheet of the chart. Quote a sheet name with spaces, as in `'My data'!B2:B13`. A title or name is a text, or `{ ref: 'B1' }` for the text of a cell. If that cell is covered by a merged one, the saved chart names the first cell of the merged area, which holds the text.

Stack several series, or show their shares with `stacked: 'percent'`:

```js
sheet.addChart(
  {
    type: 'bar',
    stacked: true,
    series: [
      { name: 'North', categories: 'A2:A13', values: 'B2:B13', color: { argb: 'FF1F77B4' } },
      { name: 'South', categories: 'A2:A13', values: 'C2:C13', color: { theme: 5 } },
    ],
    dataLabels: { value: true },
    legend: 'right',
  },
  'D22:K40',
);
```

A pie has one series:

```js
sheet.addChart(
  {
    type: 'pie',
    title: 'Share of each month',
    series: [{ categories: 'A2:A13', values: 'B2:B13' }],
    dataLabels: { percent: true, category: true },
    legend: false,
  },
  'M2:S20',
);
```

A scatter chart takes its x values from `categories`:

```js
sheet.addChart(
  {
    type: 'scatter',
    lines: true,
    series: [{ categories: 'B2:B13', values: 'C2:C13' }],
    axes: { category: { title: 'North', min: 0 }, value: { title: 'South' } },
  },
  'M22:S40',
);
```

`getCharts()` returns the new charts and those of a loaded file. To change a chart, remove it and add another one:

```js
const [chart] = sheet.getCharts();
sheet.removeChart(chart);
sheet.addChart({ ...chart.options, title: 'Sales 2026' }, chart.range);
```

| Setting         | Values                                                                                                                                                                    |
| --------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `stacked`       | `true` or `'percent'`, for column, bar, line and area charts                                                                                                              |
| `markers`       | For line and scatter charts. By default, only a scatter chart has markers.                                                                                                |
| `lines`         | For scatter charts, which have no lines by default                                                                                                                        |
| `legend`        | `'bottom'` (default), `'top'`, `'left'`, `'right'` or `false`                                                                                                             |
| `dataLabels`    | `value`, `category`, `series`, and `percent` for pie and doughnut charts                                                                                                  |
| `axes.category` | `title`, `numFmt`, `gridlines` and `reverse`. This is the x axis of a scatter chart, which also takes `min`, `max` and `majorUnit`. Pie and doughnut charts have no axes. |
| `axes.value`    | `title`, `min`, `max`, `majorUnit`, `numFmt`, `gridlines` (on by default) and `reverse`                                                                                   |
| `altText`       | A description for screen readers                                                                                                                                          |

- An unknown or unsuitable setting throws an error with its name. A reference to a missing sheet throws when you save.
- The file stores the values that the cells have when you save. Formulas count with their stored result, because ExcelTS does not calculate. As in Excel, a text among the values counts as zero, and hidden rows and columns are not shown.
- By default, inserting or deleting rows and columns changes neither the references nor the position of a chart. With [`adjustReferences`](#moving-references-with-rows-and-columns), both move with the cells, and `chart.options` shows the new references. A reference without a sheet name stays with the sheet of its chart when you rename it.
- For a loaded chart, `loaded` is `true` and `options` holds only what could be read. That is the title, the series, the axis titles, the legend and the stacking, without colors, labels or limits. The chart itself is saved as it was. If you remove it and add another one from these options, the rest is lost. Its type is `'other'` if ExcelTS cannot create it.
- `getCharts()` leaves out charts inside a group and charts with a fixed position on the page. They are still saved.
- With the streaming writer, call `addChart` before `sheet.commit()`. The rows are gone by then, so the file has the references without the values. Excel reads the cells when it opens the file. LibreOffice does too, but it shows dates on an axis as numbers unless you set `numFmt`.
- Combined charts, a second axis, trend lines, error bars and date axes are not available.

openpyxl reads the new charts and LibreOffice shows them. [A sample](https://github.com/TheGU/excelts/blob/main/test/excel-sample.mjs) with a column chart and a pie chart opens in desktop Excel without a repair message.

## Display and print settings

```js
sheet.autoFilter = { from: 'A1', to: { row: 3, column: 2 } };
sheet.views = [{ state: 'frozen', ySplit: 1, zoomScale: 110 }];
sheet.pageSetup = { orientation: 'landscape', fitToWidth: 1, fitToHeight: 0 };
sheet.pageSetup.printArea = 'A1:B3';
sheet.pageSetup.printTitlesRow = '1:1';
sheet.headerFooter.oddFooter = '&RPage &P of &N';
```

Use `sheet.pageSetup.printArea = 'C:E'` for whole columns or `'1:3'` for whole rows. Both XLSX writers save full rectangles so readers can recover them. After reload the examples become `C1:E1048576` and `A1:XFD3`. Join multiple areas with `&&`.

You can pass `autoFilter` when creating a worksheet in either writer. Use `book.addWorksheet('Sales', { autoFilter: 'A1:C20', properties: { tabColor: { argb: 'FF336699' } } })`. ExcelTS also accepts a legacy tab color string or color object as the second argument. The streaming writer accepts the older top-level `tabColor` option.

For A3 paper, use `sheet.pageSetup.paperSize = 8` or import `PaperSize` from `excelts` and use `PaperSize.A3`. The ExcelJS 4.4.0 README lists A3, but its TypeScript enum omits it. Leave the size unset for the documented Letter default. A loaded sheet without page setup is saved without it, as in ExcelJS, so it keeps the paper of the printer. Its `pageSetup` holds only the margins, `fitToPage` and the print options. Header and footer strings preserve formatting commands including `&G`.

To put a picture in a header or footer, write `&G` in a section of the text and name the picture for that section.

```js
const logo = workbook.addImage({ filename: 'logo.png', extension: 'png' });
sheet.headerFooter.oddHeader = '&L&G&CReport';
sheet.headerFooter.pictures = { oddHeader: { left: { imageId: logo, width: 120, height: 40 } } };
```

The sections are `left`, `center` and `right` of `oddHeader`, `oddFooter`, `evenHeader`, `evenFooter`, `firstHeader` and `firstFooter`. Width and height are pixels at 96 dpi. `altText` is optional. Excel shows one picture per section, and only where the text has `&G`. A picture without it is not saved, for example after you replace the text of a loaded header. Loading keeps the pictures, sizes and alternative text. Cropping, black and white and brightness settings of a loaded picture are lost.

Worksheet creation copies the top-level properties and shares nested tab colors and outline settings. Assigning `sheet.properties` directly keeps your object. The document writer includes later edits. For streaming sheets, supply these properties when you create the sheet. Six-digit RGB tab colors keep their original spelling until model capture or export.

New sheets start with `sheet.properties.dyDescent` set to 55. When an XLSX worksheet includes `sheetFormatPr` without a font descent, the reader uses 0. If that entire element is absent or skipped, ExcelTS keeps the creation defaults. ExcelJS leaves those fields unset.

Filter and conditional formatting ranges accept either A1 corner first. ExcelTS writes `D6:B3` as `B3:D6`. Internal hyperlink targets preserve the supplied spelling, including `#Data!D6:B3`.

An object assigned to `sheet.autoFilter` stays editable until document export or streaming sheet commit. ExcelTS checks the endpoints at model capture and again when writing the sheet. Loading the file returns a range string.

ExcelTS preserves worksheet filter lists, blank selection, button settings and the active filter flag when loading and saving XLSX. `sheet.autoFilter` still returns the range. Reassigning it clears the imported criteria. Changing a cell or clearing the filter leaves existing hidden rows alone. ExcelTS does not recalculate which rows should be visible. ExcelTS preserves the ordered value sort keys in a worksheet filter under `sheet.model.autoFilterCriteria?.sortState`. Editing the workbook does not sort the rows. Table sorts, independent sort ranges and sorting by color or icon remain unsupported.

A worksheet or table filter list can combine text, blanks and dates. For example, `{ values: ['TBD'], blank: true, calendarType: 'gregorian', dateGroups: [{ dateTimeGrouping: 'month', year: 2024, month: 2 }] }` selects February 2024 alongside TBD and blanks. Supply every field from year through the grouping unit. Months start at 1. ExcelTS preserves these calendar fields independently of the workbook's date system.

For a numeric interval, assign `{ and: true, rules: [{ operator: 'greaterThanOrEqual', value: '1' }, { operator: 'lessThan', value: '3' }] }` to a table column's `customFilters` and commit the table. A column can have either a list or custom comparisons. The same records are available in `sheet.model.autoFilterCriteria?.columns` for worksheet filters. ExcelTS preserves the predicates and wildcard text without evaluating them.

A frozen or split view can have both offsets set to zero or omitted. ExcelTS keeps the pane and active cell on reload. With no explicit scroll origin, a zero-offset frozen view starts at `A1` and a split view leaves `topLeftCell` undefined. To remove the pane, set the view state to `normal`.

Use `tabSelected: true` on a worksheet view to select its tab in that window. Set the workbook window's `activeTab` separately to choose the active sheet. Both `frozenSplit` and `frozen` panes in incoming files load as `state: 'frozen'`.

On a document worksheet you can edit `sheet.views[0].zoomScale` or push another view, including after loading a file. The writer validates the current settings on export. Worksheet views restore default display settings on load, including 100 percent zoom and the top left pane for a split view. For a streaming worksheet, pass `views` to `addWorksheet`. Replacing the array throws and later edits do not change streaming output.

A worksheet copies the header and footer options supplied to `addWorksheet`. If you later assign an object to `sheet.headerFooter`, edits to that object remain visible until export or streaming sheet commit. You can share it across sheets and change the text between commits.

The worksheet copies top-level `pageSetup` options on creation and shares the supplied margins. Assigning `sheet.pageSetup` later keeps that exact object, so omitted fields can be undefined. An imported ExcelJS model can have `margins: null` when the file omits page margins. ExcelTS leaves that field unset and uses standard margins on export. For streaming sheets, set `fitToPage` at creation. Edit orientation and margins before sheet commit. Print areas and titles remain editable until workbook commit. ExcelTS preserves streaming print grid lines that ExcelJS 4.4.0 omits.

Rectangular print areas, qualified named ranges and picture ranges accept either corner first. Imported XLSX and worksheet models also accept reversed merge and validation ranges. For example, `D6:B3` and `B6:D3` both select `B3:D6`. Use local A1 references for print areas and pictures. Include the sheet name when calling `workbook.definedNames.add('Data!D6:B3', 'Report')`.

Join print areas with `&&`, for example `A1:G10&&A11:G20`. ExcelTS and openpyxl read both areas from ExcelTS output. ExcelJS 4.4.0 reads only the first. Use a single print area if a downstream ExcelJS application needs to re-export the file.

## Contributing and resuming

Start with [AGENTS.md](https://github.com/TheGU/excelts/blob/main/AGENTS.md), [current handoff](https://github.com/TheGU/excelts/blob/main/docs/HANDOFF.md), [roadmap](https://github.com/TheGU/excelts/blob/main/docs/ROADMAP.md) and [architecture decisions](https://github.com/TheGU/excelts/blob/main/docs/ARCHITECTURE.md). The project uses the MIT license. ExcelJS 4.4.0 serves as an external reference.

## Local verification

Run `npm run check` for routine changes. It checks formatting, builds JavaScript and declarations, runs the Node tests and type-checks a consumer. With dependencies installed it works offline. A clean checkout can also use `npm ci --offline --ignore-scripts` if the npm cache already contains the locked packages.

For XLSX changes, set up the reference readers once outside the repository. These setup commands use the network. The ExcelJS installation is optional and isolated from the package dependencies.

```sh
reference="$HOME/.cache/excelts-reference"
python3 -m venv "$reference/reader"
"$reference/reader/bin/python" -m pip install openpyxl==3.1.5 et-xmlfile==2.0.0
npm install --prefix "$reference" --ignore-scripts --no-audit --no-fund exceljs@4.4.0
```

Run the checks offline from the repository root in a POSIX shell. The first check includes `npm run check` and the openpyxl readback. The second runs every ExcelJS runtime comparison, repeats date-sensitive examples in three time zones and verifies the runtime and workflow inventories. It stops on the first error. To repeat one comparison, run its printed filename with Node and the reference prefix, for example `node test/compare-image-examples.mjs "$reference"`.

```sh
reference="$HOME/.cache/excelts-reference"
. "$reference/reader/bin/activate"
npm run verify:local
sh test/compare-all.sh "$reference"
```

`npm run check:package` verifies that the offline npm dry run contains exactly the expected sources, JavaScript, declarations, source maps, all four browser script files with license notices and package metadata. It runs in `verify:local`. If obsolete compiler output is detected, move the previous `dist` and `lib` directories aside and rebuild. The compiler now writes the ESM library to `lib`. Browser assets stay in `dist`.

To [check TypeScript migrations](https://github.com/TheGU/excelts/blob/main/docs/COMPATIBILITY.md#typescript-migration-fixtures), install TypeScript 5.9.3 in the isolated reference prefix and run `node test/consumer-compatibility.mjs "$reference"`. Pass a second prefix if the compiler is installed separately. With Bluebird available in the isolated prefix, run `node test/promise-provider.mjs "$reference"` to check the optional Promise integration.

To check the newer features in desktop Excel, run `node test/excel-sample.mjs <folder>` and open the two workbooks. The script says what to look for.

To repeat random row and column edits in LibreOffice and compare the references, run `node test/reference-moves.mjs`. It needs `soffice` on PATH and the `uno` module of Python.

To recalculate uncached table totals in a local English-language LibreOffice installation, run `node test/table-calculation.mjs "$reference"` with `soffice` on PATH.

For an optional independent streaming reader check, install XlsxWriter 3.2.9 in the same virtual environment and run `python3 test/reader-input.py` offline.

For an optional independent drawing check, install Pillow 13.0.0 in the same virtual environment and run `python3 test/image-readback.py` offline.

With the npm cache populated, `sh test/packed.sh` installs the tarball offline and verifies a TypeScript consumer, Node and all three browser builds in a VM. The project pins esbuild as a development dependency. Pass additional Node executable paths as arguments. For an optional real browser test, install Python Playwright separately and set the path to a local Chromium executable.

```sh
EXCELTS_CHROMIUM=/usr/bin/chromium sh test/packed.sh
```

Set `EXCELTS_PACK_OUT` to a new local filename ending in `.tgz` when running `test/packed.sh` to retain the tested archive for an isolated migration pilot. A file at that path is never overwritten.

For dependency changes, a local Trivy installation with a previously downloaded vulnerability database can scan the lockfile. Refresh the database when online before relying on the result for a release.

```sh
trivy fs --scanners vuln --offline-scan --skip-db-update --skip-java-db-update --severity HIGH,CRITICAL --exit-code 1 .
```

### Upstream specs and sample workbooks

ExcelJS's own 4.4.0 specs and the XlsxWriter comparison workbooks are optional external checks. Clone them and install the spec dependencies listed in the ExcelJS checkout's `package.json` once. Later runs work offline:

```sh
reference="$HOME/.cache/excelts-reference"
git clone --depth 1 --branch v4.4.0 https://github.com/exceljs/exceljs "$reference/exceljs"
git clone --depth 1 https://github.com/jmcnamara/XlsxWriter "$reference/XlsxWriter"
npm install --prefix "$reference/specs" --ignore-scripts --no-audit --no-fund mocha@^7.2.0 chai@^4.2.0 chai-datetime@^1.7.0 chai-xml@^0.3.2 dirty-chai@^2.0.1 express@^4.16.4 got@^9.0.0 archiver@^5.0.0 dayjs@^1.8.34 fast-csv@^4.3.1 jszip@^3.10.1 readable-stream@^3.6.0 saxes@^5.0.1 tmp@^0.2.0 unzipper@^0.10.11 uuid@^8.3.0
node test/upstream-specs.mjs "$reference/exceljs" "$reference/specs"
node test/corpus.mjs "$reference" "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
"$reference/reader/bin/python" test/resave-readback.py "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
"$reference/reader/bin/python" test/kept-parts.py "$reference/exceljs/spec/integration/data" "$reference/XlsxWriter/xlsxwriter/test/comparison"
node test/chart-files.mjs "$reference/XlsxWriter/xlsxwriter/test/comparison/xlsx_files"
```

Run all five after `npm run build`. The first lists known differences and fails on anything else, including an incomplete run. Add `--reference` to run the specs against ExcelJS as a control. The second opens each workbook with both libraries, then saves and reloads it with ExcelTS. The third saves each workbook with ExcelTS and fails if openpyxl finds content missing or changed in the copy, apart from the differences listed in the script. It compares pictures only when Pillow is installed. The fourth compares the XML of every chart, shape and pivot table before and after the save. The fifth builds charts of Excel again with `addChart` and compares their XML and stored values. Keep both checkouts outside the repository.

## Hosted verification

Pushes and pull requests do not start GitHub Actions. Reserve **Actions → Manual verification → Run workflow** for releases or important checks that require a hosted runner. The default uses one Node 24 job with openpyxl. Select `full_matrix` to add Node 22 and 26. Each job has a 10-minute timeout. The workflow only verifies the code and never publishes a package.
