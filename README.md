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

## Columns, rows, and cells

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

This is a sparse workbook model: only created or loaded cells are stored. It does not currently implement row insertion, deletion, splicing, or merged cells.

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

Conditional formatting, theme management, and rich-text run layout beyond the supported run font fields are not implemented.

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

Freeze header rows and key columns with `freezePanes`. The values are the number of leading rows and columns to keep visible:

```js
worksheet.freezePanes = { rows: 1 };
// Or freeze both the header and the first column:
worksheet.freezePanes = { rows: 1, columns: 1 };
```

Worksheets may be visible, hidden, or very hidden. Columns may be hidden as shown in the column example.

```js
const options = workbook.addWorksheet('Options', { state: 'veryHidden' });
options.columns = [{ header: 'Status' }];
options.addRow(['Ready']);

worksheet.getCell(2, 1).protection = { locked: false };
await worksheet.protect('example-password');

// Remove protection from the in-memory model before writing again:
worksheet.unprotect();
```

Worksheet protection and hidden states are Excel usability features, not encryption or confidentiality controls. Do not store secrets in hidden sheets. Password protection uses Web Crypto when generating a password hash; provide a runtime with `crypto.subtle`.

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
| Workbook and sheets | Create workbook/sheets, rename and look up sheets, visible/hidden/very-hidden state, freeze panes | Workbook properties, zoom, sheet removal, page setup, headers/footers |
| Rows and columns | Keyed or positional `addRow`, sparse cell access, iteration, column keys/width/hidden/style | Insert/delete/splice rows, merged cells, outline/group features |
| Cell values | String, number, boolean, date, null, formula with cached result, external hyperlink, rich text, Excel error | Formula calculation, shared/array formulas, internal hyperlinks |
| Formatting | Font, pattern fill, number format, alignment, cell borders, cell locked/hidden flags | Conditional formatting, full theme/style feature set |
| Worksheet behavior | AutoFilter range, list/whole/decimal/date/text-length validation, protection, frozen panes, hidden columns/sheets | Tables, charts, images, comments/notes, pivots, custom-formula validation |
| File formats | XLSX buffer writing and bounded XLSX reading | XLS, CSV, streaming reader/writer, JSON serialization |
| XLSX input structures | The workbook structures represented by the model | Defined names, external workbook references, 1904 date system, merged cells, tables, conditional formatting, drawings, and unsupported extension parts |

When the reader encounters an unsupported structure, it reports a typed `UnsupportedFeatureError` rather than claiming to preserve that feature. If your files depend on unsupported features, retain a parser/writer that supports them until this package adds and validates those capabilities.

## Development commands

Use Node.js 24 or newer in this package repository:

```shell
npm ci
npm run build
npm run typecheck
npm test
```

