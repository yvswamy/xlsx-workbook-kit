# xlsx-workbook-kit

A reusable TypeScript package for creating and reading `.xlsx` workbooks in Node.js and browser applications. It provides a small typed workbook model and XLSX serialization.

The documentation is organized like a spreadsheet library guide: install the package, create and inspect workbook data, apply supported features, then write or read an XLSX file. The package implements a focused set of spreadsheet features.

## Contents

- [Requirements and installation](#requirements-and-installation)
- [Quick start](#quick-start)
- [Workbook and worksheet management](#workbook-and-worksheet-management)
- [Columns, rows, and cells](#columns-rows-and-cells)
- [Cell values](#cell-values)
- [Styles and formatting](#styles-and-formatting)
- [Tables](#tables)
- [Images](#images)
- [Cell notes](#cell-notes)
- [AutoFilter and data validation](#autofilter-and-data-validation)
- [Worksheet views, visibility, and protection](#worksheet-views-visibility-and-protection)
- [Writing XLSX files](#writing-xlsx-files)
- [Reading XLSX files](#reading-xlsx-files)
- [Archive validation and resource limits](#archive-validation-and-resource-limits)
- [Error handling](#error-handling)
- [Browser use](#browser-use)
- [Supported features and limitations](#supported-features-and-limitations)
- [Development commands](#development-commands)

## Requirements and installation

- Node.js 24 or newer for Node.js projects.
- ECMAScript modules (ESM). The package currently does not provide a CommonJS entry point.
- A browser build tool for browser projects, such as the bundler already used by the consuming application.

Install the package with npm:

```shell
npm install xlsx-workbook-kit
```

## Quick start

This example creates an XLSX workbook in memory and writes it to disk in Node.js:

```js
import { mkdir, writeFile } from 'node:fs/promises';
import { Workbook } from 'xlsx-workbook-kit';

const workbook = new Workbook();
const worksheet = workbook.addWorksheet('Report');

worksheet.columns = [
  { header: 'Record ID', key: 'id', width: 16 },
  { header: 'Description', key: 'description', width: 32 },
  { header: 'Status', key: 'status', width: 18 },
  { header: 'Value', key: 'value', width: 14 },
];

worksheet.addRow({ id: 'R-1001', description: 'First record', status: 'Ready', value: 42 });
worksheet.addRow({ id: 'R-1002', description: 'Second record', status: 'Blocked', value: 18 });

const xlsx = await workbook.xlsx.writeBuffer();
await mkdir('output', { recursive: true });
await writeFile('output/report.xlsx', new Uint8Array(xlsx));
```

`writeBuffer()` returns an `ArrayBuffer`. The package does not choose a file path or provide a server upload/download flow; the consuming application handles those operations.

## Workbook and worksheet management

Create a workbook, add sheets, and look them up by name or ID:

```js
import { Workbook } from 'xlsx-workbook-kit';

const workbook = new Workbook();
const summary = workbook.addWorksheet('Summary');
const details = workbook.addWorksheet('Details', { defaultRowHeight: 20 });

console.log(workbook.worksheets.length); // 2
console.log(workbook.getWorksheet('Details') === details); // true
console.log(workbook.getWorksheet(1) === summary); // true
```

Worksheet names are checked for empty names, duplicates, reserved characters, Excel's 31-character limit, and the reserved name `History`. A worksheet can be renamed through its `name` property.

### Active worksheet

Choose the sheet Excel displays when the workbook opens. Assign a worksheet from this workbook, its name, or its one-based ID. Reading `activeWorksheet` returns the worksheet object or `undefined` if no sheet is visible.

```js
workbook.activeWorksheet = details;
console.log(workbook.activeWorksheet.name); // Details

workbook.activeWorksheet = 'Summary';
workbook.activeWorksheet = details.id;
workbook.activeWorksheet = undefined; // Use the first visible sheet
```

Selecting a missing, hidden, very hidden, or foreign sheet throws `ValidationError`. If you hide the selected sheet, the first visible sheet takes its place while the selection is hidden. On import, a saved selection matching the first visible sheet uses the automatic fallback. Excel stores only the tab position, so the file cannot distinguish those choices.

### Workbook properties

Set document metadata through `workbook.properties`. The exported `WorkbookProperties` type makes every field optional. Use `creator` for the author.

```js
workbook.properties = {
  creator: 'Reporting Service',
  lastModifiedBy: 'Finance',
  title: 'Monthly report',
  subject: 'Operations',
  description: 'Sales by region',
  keywords: 'sales, regions',
  category: 'Reports',
  company: 'Example Company',
  created: new Date('2026-12-01T00:00:00Z'),
  modified: new Date('2026-12-17T00:00:00Z'),
};
```

Both `XlsxReader.readBuffer()` and `workbook.xlsx.load()` restore these fields. Loading replaces previous properties. Use strings for text and valid JavaScript `Date` objects for timestamps (UTC years 0001–9999). The writer uses UTC ISO timestamps and preserves empty strings. It omits unset fields and adds no property parts for an empty object. Invalid text, XML characters or dates cause a `ValidationError` when writing. Custom properties are not preserved.

## Columns, rows, and cells

Set `defaultRowHeight` in points when creating a worksheet or assign it later. The default is 15. Fractional heights are supported. Values outside 0–409.5 or non-finite numbers throw `ValidationError`.

```js
const ledger = workbook.addWorksheet('Ledger', { defaultRowHeight: 22.5 });
ledger.defaultRowHeight = 18;
```

This setting applies to the whole worksheet. Excel treats zero as a hidden default for unused rows. Rows with data can remain visible. Individual row height overrides are not supported.

Set `defaultColumnWidth` for columns without an explicit width. Changing the default updates existing inherited columns and applies to new columns. Assign `undefined` to restore the original behavior, where modeled columns default to 9 and Excel chooses the width for untouched columns.

```js
const inventory = workbook.addWorksheet('Inventory', { defaultColumnWidth: 18.5 });
inventory.columns = [{ header: 'Item' }, { header: 'Quantity', width: 12 }];
inventory.defaultColumnWidth = 20; // Item becomes 20. Quantity stays at 12.
```

Use a finite number greater than 0 and less than 256. The value uses the same XLSX width units as `column.width`. Excel includes padding in stored widths, so the number in its width dialog may differ. Use `column.hidden` to hide a column.

Set column definitions to create headers, keys, widths, hidden columns, and column-level styles. Keyed rows map object properties to the matching column keys:

```js
const worksheet = workbook.addWorksheet('Records');

worksheet.columns = [
  { header: 'ID', key: 'id', width: 14 },
  { header: 'Name', key: 'name', width: 28 },
  { header: 'Internal note', key: 'note', width: 24, hidden: true },
];

worksheet.addRow({ id: 'A-17', name: 'Example record', note: 'For internal use' });
worksheet.addRow(['A-18', 'Another record', 'Follow up']);

const cell = worksheet.getCell(2, 2); // Row 2, column 2 (B2)
console.log(cell.text);

const columnByKey = worksheet.getColumn('name');
const columnByLetter = worksheet.getColumn('B');
```

The workbook model also provides:

- `worksheet.getRow(rowNumber)` and `worksheet.getCell(rowNumber, columnNumber)`.
- `worksheet.eachRow(callback, includeEmpty?)` and `row.eachCell(callback, includeEmpty?)`.
- `worksheet.eachCell(callback)` for visiting stored cells.
- `worksheet.rowCount` and `worksheet.columnCount` for the highest modeled row and column.
- `row.values`, `row.font`, `row.fill`, `row.alignment`, `row.border`, and the corresponding cell properties.

Iteration example:

```js
worksheet.eachRow((row, rowNumber) => {
  row.eachCell((cell, columnNumber) => {
    console.log({ rowNumber, columnNumber, value: cell.value, text: cell.text });
  });
});
```

This is a sparse workbook model: only created or loaded cells are stored. It does not currently implement row insertion, deletion, or splicing. Merged ranges are supported with `mergeCells()` and `unmergeCells()`.

```js
worksheet.mergeCells('A1:C1');
worksheet.getCell(1, 1).value = 'Quarterly report';
// Remove the merge later with:
worksheet.unmergeCells('A1:C1');
```

The range must run from its top-left address to its bottom-right address, span at least two cells, and not overlap another merged range. Only the top-left cell may contain a value. Existing merged ranges are read from XLSX files and written back when the workbook is saved.

## Cell values

The `CellValue` type supports:

| Value | Example |
| --- | --- |
| String, number, boolean, or empty value | `cell.value = 'Ready'`, `cell.value = 25`, `cell.value = true`, `cell.value = null` |
| Date | `cell.value = new Date()` |
| Formula with optional cached result | `cell.value = { formula: 'SUM(D2:D5)', result: 42 }` |
| External hyperlink | `cell.value = { text: 'Open', hyperlink: 'https://example.com' }` |
| Rich text | `cell.value = { richText: [{ text: 'Important ', font: { bold: true } }, { text: 'note' }] }` |
| Excel error value | `cell.value = { error: '#N/A' }` |

Formulas are stored in the workbook; the package does not calculate them. A cached `result` is optional. Shared and array formulas are not supported.

### Cell hyperlinks

Use the existing `HyperlinkValue` object for web, email and internal links. The `text` field supplies the cell label and `tooltip` is optional.

```js
worksheet.getCell(2, 1).value = { text: 'Docs', hyperlink: 'https://example.com/docs#intro' };
worksheet.getCell(3, 1).value = { text: 'Email', hyperlink: 'mailto:team@example.com' };
worksheet.getCell(4, 1).value = {
  text: 'See details',
  hyperlink: "#'Sales Report'!B2",
  tooltip: 'Jump to sales',
};
worksheet.getCell(5, 1).value = { text: 'Back to top', hyperlink: '#A1' };
```

A leading `#` marks an Excel location within the workbook. Quote sheet names containing spaces and double embedded apostrophes, as in `#'O''Brien'!A1`. A fragment following a web address stays part of that address. The package stores destinations as supplied. It does not open links, check whether a destination exists, or update references when a sheet is renamed.

## Styles and formatting

Styles can be assigned to columns, rows, or cells. Supported style properties are:

- **Font:** name, size, bold, italic, underline, and ARGB, theme, or indexed color.
- **Fill:** pattern fill and foreground/background colors.
- **Number format:** built-in Excel number formats and custom format strings.
- **Alignment:** horizontal/vertical alignment, text wrapping, rotation, and indentation.
- **Borders:** thin, medium, thick, dashed, dotted, double, and other common line styles on each cell edge.
- **Cell protection:** locked and hidden formula flags.

```js
const header = worksheet.getRow(1);
header.font = { bold: true, color: { argb: 'FFFFFFFF' } };
header.fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF1F4E78' },
};
header.alignment = { vertical: 'middle', wrapText: true };

const amount = worksheet.getCell(2, 4);
amount.numFmt = '$#,##0.00';
amount.alignment = { horizontal: 'right' };

worksheet.setCellStyle('B2', { font: { italic: true } });

worksheet.getCell(2, 4).border = {
  bottom: { style: 'thin', color: { argb: 'FF1F4E78' } },
};
```

### Cell indentation

Set `alignment.indent` to a whole number from 0 to 250. Use 0 to remove indentation. Invalid levels cause `writeBuffer()` to throw `ValidationError`.

```js
const item = worksheet.getCell(2, 2);
item.alignment = { horizontal: 'left', indent: 2, wrapText: true };

// Change the indent while keeping the other alignment settings.
item.alignment = { ...item.alignment, indent: 1 };
```

Indentation changes how Excel displays the cell and leaves its value unchanged.

Add formula-based or cell-value conditional formatting with font, fill, and border differential styles:

```js
worksheet.addConditionalFormatting({
  range: 'D2:D100',
  type: 'cellIs',
  operator: 'greaterThan',
  formula: '100',
  style: {
    font: { bold: true, color: { argb: 'FF9C0006' } },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } },
  },
  stopIfTrue: true,
});

worksheet.addConditionalFormatting({
  range: 'A2:C100',
  type: 'expression',
  formula: '=MOD(ROW(),2)=0',
  style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEAF2F8' } } },
});
```

Cell-value rules support `between`, `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, and `lessThanOrEqual`. Formula rules require one formula; cell-value rules require one or two formula values based on the operator. Priority is assigned automatically unless supplied. Color scales, data bars, icon sets, text/time-period rules, and differential alignment or number formats are not supported; the reader raises `UnsupportedFeatureError` for unsupported rules or differential-style properties. Theme management and richer rich-text run layout are also not implemented.

## Tables

Create a table over worksheet cells that already contain a header row and data:

```js
const worksheet = workbook.addWorksheet('Orders');
worksheet.addRow(['Product', 'Quantity', 'Price']);
worksheet.addRow(['Notebook', 4, 3.5]);
worksheet.addRow(['Pen', 12, 1.25]);

worksheet.addTable({
  name: 'OrderTable',
  ref: 'A1:C3',
  columns: ['Product', 'Quantity', 'Price'],
  style: {
    name: 'TableStyleMedium2',
    showRowStripes: true,
  },
});
```

The range includes the header row and all table data rows. The first worksheet row in the range is the table header; supplied column names must match existing header values, or they are written into empty header cells. Table names and column names must be unique, and table ranges on the same worksheet cannot overlap one another or merged cells. The reader and writer preserve table names, ranges, column names, built-in table styles, and style flags.

Table totals rows, calculated columns, custom filter/sort criteria, and slicers are not modeled yet. The reader reports a typed `UnsupportedFeatureError` when these appear in an input table.

## Images

Embed a PNG or JPEG image and anchor it to a cell range. The range is inclusive; the image is stretched to fill the range:

```js
const imageBytes = new Uint8Array(await imageFile.arrayBuffer());

worksheet.addImage({
  data: imageBytes,
  extension: 'png',
  range: 'B2:E8',
});
```

The package supports embedded PNG and JPEG pictures with two-cell anchors. Each image is limited to 25 MiB, and images in one workbook are limited to 50 MiB total. SVG, GIF, BMP, external linked images, charts, shapes, and precise sub-cell offsets are not supported. Imported pictures are normalized to the cell range they occupy.

## Cell notes

Set a traditional Excel note on a cell with `note.text` and an optional author:

```js
worksheet.getCell(2, 2).note = {
  text: 'Confirm this value with the project owner.',
  author: 'Veera',
};
```

The reader and writer preserve note text and author. Threaded comments, rich-text formatting inside notes, and note box position/format customization are not modeled.

## AutoFilter and data validation

Set a worksheet AutoFilter range with one-based row and column coordinates:

```js
worksheet.autoFilter = {
  from: { row: 1, column: 1 },
  to: { row: worksheet.rowCount, column: worksheet.columnCount },
};
```

The package supports list, whole-number, decimal, date, and text-length validation on cells. `formulae` holds an inline list or worksheet range formula for list validation, or one/two bounds for the other types:

```js
worksheet.getCell(2, 3).dataValidation = {
  type: 'list',
  allowBlank: true,
  formulae: ['"Ready,Blocked,Complete"'],
  showErrorMessage: true,
  errorStyle: 'stop',
  errorTitle: 'Choose a listed value',
  error: 'Select a value from the dropdown.',
};

// Or refer to a range in the same workbook:
worksheet.getCell(3, 3).dataValidation = {
  type: 'list',
  formulae: ['=Options!$A$1:$A$3'],
};

worksheet.getCell(2, 4).dataValidation = {
  type: 'whole',
  operator: 'between',
  formulae: ['1', '100'],
  showErrorMessage: true,
};

worksheet.getCell(2, 5).dataValidation = {
  type: 'date',
  operator: 'greaterThanOrEqual',
  formulae: ['=DATE(2026,1,1)'],
};
```

For `between` and `notBetween`, provide two formula values. Other operators take one. List validation supports one or two formula values. Custom-formula validation is not currently modeled.

## Worksheet views, visibility, and protection

Set the initial on-screen zoom for each worksheet with `zoomScale`. Use a whole percentage from 10 to 400. The default is 100. Invalid values throw `ValidationError`. Zoom works with hidden gridlines and frozen panes and does not control print scaling.

```js
const summarySheet = workbook.addWorksheet('Overview', { zoomScale: 125 });
summarySheet.zoomScale = 90; // Open this sheet at 90%
```

Gridlines are visible by default. Set `showGridLines` when adding a worksheet or change it later. This boolean controls the on-screen gridlines for that sheet, including when panes are frozen. Cell borders and printed gridlines are separate settings.

```js
const dashboard = workbook.addWorksheet('Dashboard', { showGridLines: false });
dashboard.showGridLines = true; // Show gridlines again
```

Freeze header rows and key columns with `freezePanes`. The values are the number of leading rows and columns to keep visible:

```js
worksheet.freezePanes = { rows: 1 };
// Or freeze both the header and the first column:
worksheet.freezePanes = { rows: 1, columns: 1 };
```

Set `state` when adding a worksheet or change `worksheet.state` later. The default is `'visible'`. Excel lists `'hidden'` sheets in its Unhide dialog and excludes `'veryHidden'` sheets. Invalid states throw `ValidationError`.

Keep at least one sheet visible. By default, the writer selects the first visible tab so Excel preserves the hidden sheets. The writer still accepts all-hidden workbooks for compatibility, but Excel may make a sheet visible when opening them.

```js
const archive = workbook.addWorksheet('Archive', { state: 'hidden' });
archive.state = 'visible'; // Show the tab again.

const options = workbook.addWorksheet('Options', { state: 'veryHidden' });
options.columns = [{ header: 'Status' }];
options.addRow(['Ready']);

worksheet.getCell(2, 1).protection = { locked: false };
await worksheet.protect('example-password');

// Remove protection from the in-memory model before writing again:
worksheet.unprotect();
```

Worksheet protection and hidden states are Excel usability features, not encryption or confidentiality controls. Do not store secrets in hidden sheets. Password protection uses Web Crypto when generating a password hash; provide a runtime with `crypto.subtle`.

### Sheet tab colors

Set `tabColor` when creating a worksheet or assign a new color later. Read it through `worksheet.tabColor`. The default is `null`.

```js
const report = workbook.addWorksheet('Report', { tabColor: { argb: 'FF4472C4' } });
report.tabColor = { theme: 4, tint: 0.25 }; // Lighter theme shade
report.tabColor = { indexed: 10 };         // Palette color
report.tabColor = null;                    // Clear the color
```

The exported `WorksheetTabColor` type accepts one color source. Use eight hexadecimal ARGB digits without `#`, a theme index (0–11), a palette index (0–65), or `{ auto: true }`. An optional `tint` ranges from -1 to 1. Invalid assignments throw `ValidationError`. Replace the whole color object to change it.

Use ARGB for a fixed color. Theme and indexed colors depend on the workbook theme and palette. Excel may round tints and save automatic color as the default.

## Writing XLSX files

`workbook.xlsx.writeBuffer()` generates an XLSX `ArrayBuffer`. Save, download, or upload that buffer using the consuming application's own I/O facilities.

Node.js file example:

```js
import { writeFile } from 'node:fs/promises';

const arrayBuffer = await workbook.xlsx.writeBuffer();
await writeFile('report.xlsx', new Uint8Array(arrayBuffer));
```

The generated workbook requests recalculation when opened in Excel, but the package itself does not evaluate formula expressions.

## Reading XLSX files

Use `workbook.xlsx.load(arrayBuffer)` to populate an existing workbook, or `XlsxReader.readBuffer()` to receive a new workbook:

```js
import { readFile } from 'node:fs/promises';
import { Workbook, XlsxReader } from 'xlsx-workbook-kit';

const bytes = await readFile('report.xlsx');
const arrayBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);

const workbook = new Workbook();
await workbook.xlsx.load(arrayBuffer);
const firstSheet = workbook.worksheets[0];

const parsedWorkbook = await new XlsxReader().readBuffer(arrayBuffer);
```

`workbook.xlsx.load()` replaces the contents of that workbook instance. Both reader entry points run the package's archive checks automatically. The reader accepts `.xlsx` data only; it does not read legacy `.xls` or CSV files.

## Archive validation and resource limits

The reader checks ZIP metadata before extracting workbook XML and applies byte limits while reading XML parts. The default limits are:

| Limit | Default |
| --- | ---: |
| Compressed input | 50 MiB |
| ZIP entries | 1,000 |
| Expanded size per entry | 25 MiB |
| Total expanded archive size | 200 MiB |
| Compression ratio per entry | 200:1 |
| Worksheets | 100 |
| Rows per worksheet | 100,000 |
| Cells per workbook | 500,000 |
| Shared strings part | 50 MiB |

Pass custom limits to either reader API:

```js
import { DEFAULT_ARCHIVE_LIMITS, XlsxReader, Workbook } from 'xlsx-workbook-kit';

const limits = {
  ...DEFAULT_ARCHIVE_LIMITS,
  maxInputBytes: 10 * 1024 * 1024,
  maxCells: 100_000,
};

const parsed = await new XlsxReader().readBuffer(arrayBuffer, limits);

const existing = new Workbook();
await existing.xlsx.load(arrayBuffer, limits);
```

`assertSafeXlsx(arrayBuffer, limits?)` is an optional archive-metadata preflight for consumers that will pass the same upload to a **different** XLSX parser. Do not call it as an extra step before this package's own reader; the reader already performs the same checks.

```js
import { assertSafeXlsx } from 'xlsx-workbook-kit';

await assertSafeXlsx(arrayBuffer); // Metadata validation only; does not return a workbook.
```

The archive checks reduce resource-exhaustion risk; they do not make every arbitrary workbook safe to process or guarantee compatibility with every XLSX producer.

## Error handling

The package exports typed errors so a consumer can distinguish invalid input, exceeded resource limits, unsupported workbook features, and invalid API values:

```js
import {
  InvalidWorkbookError,
  ResourceLimitError,
  UnsupportedFeatureError,
  ValidationError,
} from 'xlsx-workbook-kit';

try {
  await workbook.xlsx.load(arrayBuffer);
} catch (error) {
  if (error instanceof ResourceLimitError) {
    console.error('The workbook exceeds configured resource limits.');
  } else if (error instanceof UnsupportedFeatureError) {
    console.error('The workbook uses a feature this package does not model.');
  } else if (error instanceof InvalidWorkbookError) {
    console.error('The input is not a valid supported XLSX workbook.');
  } else if (error instanceof ValidationError) {
    console.error('The workbook model contains an invalid value or setting.');
  } else {
    throw error;
  }
}
```

These classes extend the exported `XlsxPackageError` base class.

## Browser use

Bundle the ESM package with the consuming application's existing browser bundler. The browser handles file selection and download; the package handles workbook parsing and generation.

```js
import { Workbook } from 'xlsx-workbook-kit';

async function importWorkbook(file) {
  const workbook = new Workbook();
  await workbook.xlsx.load(await file.arrayBuffer());
  return workbook;
}

async function downloadWorkbook(workbook) {
  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = 'report.xlsx';
  link.click();
  URL.revokeObjectURL(url);
}
```

The package entry point can be bundled for browser use. Browser compatibility depends on the consuming bundler and runtime, so verify it against your supported targets.

## Supported features and limitations

| Area | Supported now | Not currently supported |
| --- | --- | --- |
| Workbook and sheets | Create workbook/sheets, rename and look up sheets, select the active worksheet, visible/hidden/very-hidden state, freeze panes, gridline visibility, worksheet zoom, workbook properties, sheet tab colors | Sheet removal, page setup, headers/footers |
| Rows and columns | Keyed or positional `addRow`, sparse cell access, iteration, column keys/width/hidden/style, default row height and column width, merged ranges | Individual row heights, insert/delete/splice rows, outline/group features |
| Cell values | String, number, boolean, date, null, formula with cached result, web, email and internal hyperlinks, rich text, Excel error | Formula calculation, shared/array formulas |
| Formatting | Font, pattern fill, number format, alignment, cell borders, cell locked/hidden flags, formula and cell-value conditional formatting with font/fill/border | Color scales, data bars, icon sets, other rule types, differential alignment/number formats, full theme/style feature set |
| Worksheet behavior | AutoFilter range, tables with header columns and style settings, embedded PNG/JPEG images, traditional cell notes, list/whole/decimal/date/text-length validation, protection, frozen panes, merged ranges, hidden columns/sheets | Charts, shapes, threaded comments, pivots, table totals/calculated columns, slicers, custom-formula validation |
| File formats | XLSX buffer writing and bounded XLSX reading | XLS, CSV, streaming reader/writer, JSON serialization |
| XLSX input structures | The workbook structures represented by the model, including merged ranges, basic tables, supported conditional formatting rules, image drawings, and traditional notes | Defined names, external workbook references, 1904 date system, unsupported conditional formatting rules, charts/shapes, threaded comments, and unsupported extension parts |

When the reader encounters an unsupported structure, it reports a typed `UnsupportedFeatureError` rather than claiming to preserve that feature. If your files depend on unsupported features, use a parser or writer that supports those features.

## Development commands

Use Node.js 24 or newer in this package repository:

```shell
npm ci
npm run build
npm run typecheck
npm test
```

