import test from 'node:test';
import assert from 'node:assert/strict';
import { TextWriter, Uint8ArrayReader, ZipReader } from '@zip.js/zip.js';
import { assertSafeXlsx, DEFAULT_ARCHIVE_LIMITS, InvalidWorkbookError, ResourceLimitError, ValidationError, Workbook, XlsxReader } from '../dist/index.js';
import { parseSafeXml } from '../dist/io/safe-xml.js';

async function readEntries(buffer) {
  const reader = new ZipReader(new Uint8ArrayReader(new Uint8Array(buffer)));
  try {
    const entries = await reader.getEntries();
    const contents = new Map();
    for (const entry of entries) {
      contents.set(entry.filename, await entry.getData(new TextWriter()));
    }
    return contents;
  } finally {
    await reader.close();
  }
}

test('writeBuffer creates an XLSX ZIP package with workbook and worksheet parts', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Data & Results');
  worksheet.addRow(['A & B', 42, true, new Date('2025-01-01T00:00:00.000Z')]);
  worksheet.getCell(2, 1).value = { formula: '1+2', result: 3 };
  worksheet.getCell(2, 2).value = { text: 'Open site', hyperlink: 'https://example.com', tooltip: 'Example' };
  worksheet.getCell(2, 3).value = { richText: [{ text: 'Hello ' }, { text: 'world' }] };
  worksheet.getCell(2, 4).value = { error: '#N/A' };

  const buffer = await workbook.xlsx.writeBuffer();
  assert.ok(buffer instanceof ArrayBuffer);
  assert.equal(new Uint8Array(buffer)[0], 0x50);
  assert.equal(new Uint8Array(buffer)[1], 0x4b);

  const entries = await readEntries(buffer);
  assert.ok(entries.has('[Content_Types].xml'));
  assert.ok(entries.has('xl/styles.xml'));
  assert.match(entries.get('xl/workbook.xml'), /Data &amp; Results/);

  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /A &amp; B/);
  assert.match(sheet, /<v>42<\/v>/);
  assert.match(sheet, /t="b"><v>1<\/v>/);
  assert.match(sheet, /<f>1\+2<\/f><v>3<\/v>/);
  assert.match(sheet, /Hello <\/t><\/r><r><t>world/);
  assert.match(sheet, /t="e"><v>#N\/A<\/v>/);
  assert.match(sheet, /<hyperlink ref="B2" r:id="rId1" tooltip="Example"\/>/);
  assert.match(entries.get('xl/worksheets/_rels/sheet1.xml.rels'), /Target="https:\/\/example.com"/);
});

test('writeBuffer rejects a workbook without worksheets and unsupported formulas', async () => {
  await assert.rejects(() => new Workbook().xlsx.writeBuffer(), ValidationError);

  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell(1, 1).value = {
    formula: 'SUM(A1:A2)',
    shareType: 'array',
    ref: 'A1:A2',
  };
  await assert.rejects(() => workbook.xlsx.writeBuffer(), /Shared or array formulas/);
});

test('writeBuffer rejects XML-invalid text instead of emitting a broken package', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell(1, 1).value = 'invalid\u0001text';
  await assert.rejects(() => workbook.xlsx.writeBuffer(), /not allowed in XML/);
});

test('writeBuffer serializes styles and modeled worksheet features', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Hidden', { state: 'veryHidden' });
  worksheet.columns = [{ header: 'Choice', key: 'choice', width: 24, hidden: true }];
  worksheet.getCell(1, 1).font = { bold: true, color: { argb: 'FFFF0000' } };
  worksheet.getCell(1, 1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD3D3D3' } };
  worksheet.getCell(1, 1).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  worksheet.getCell(2, 1).numFmt = '0.00';
  worksheet.getCell(2, 1).protection = { locked: false };
  worksheet.getCell(2, 1).dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['"One,Two"'],
    showErrorMessage: true,
    errorTitle: 'Invalid choice',
    error: 'Choose an item from the list',
  };
  worksheet.getCell(2, 1).value = 1.25;
  worksheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 10, column: 1 } };
  worksheet.protection = { selectLockedCells: false, formatCells: true, autoFilter: true };

  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const styles = entries.get('xl/styles.xml');
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(entries.get('xl/workbook.xml'), /state="veryHidden"/);
  assert.match(styles, /<b\/>/);
  assert.match(styles, /rgb="FFFF0000"/);
  assert.match(styles, /patternType="solid"/);
  assert.match(styles, /numFmtId="2"/);
  assert.match(styles, /locked="0"/);
  assert.match(sheet, /width="24" customWidth="1" hidden="1"/);
  assert.match(sheet, /<sheetProtection sheet="1" selectLockedCells="1" formatCells="0" autoFilter="0"\/>/);
  assert.match(sheet, /<autoFilter ref="A1:A10"\/>/);
  assert.match(sheet, /<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="Invalid choice" error="Choose an item from the list" sqref="A2"><formula1>"One,Two"<\/formula1><\/dataValidation>/);
});

test('writeBuffer applies row styles to existing cells that only have default protection', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Row Formatting');
  worksheet.columns = [{ header: 'First' }, { header: 'Second' }];
  worksheet.getRow(1).font = { bold: true };
  worksheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF245A81' } };

  const entries = await readEntries(await workbook.xlsx.writeBuffer());
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /<c r="A1" s="1"/);
  assert.match(sheet, /<c r="B1" s="1"/);
});

test('writeBuffer hashes worksheet protection passwords with a salted SHA-512 hash', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Protected').protection = { password: 'local-test-password' };
  const buffer = await workbook.xlsx.writeBuffer();
  const entries = await readEntries(buffer);
  const sheet = entries.get('xl/worksheets/sheet1.xml');
  assert.match(sheet, /algorithmName="SHA-512"/);
  assert.match(sheet, /hashValue="[A-Za-z0-9+/]{86}=="/);
  assert.match(sheet, /saltValue="[A-Za-z0-9+/]{22}=="/);
  assert.match(sheet, /spinCount="100000"/);

  const loaded = await new XlsxReader().readBuffer(buffer);
  const roundTripped = await readEntries(await loaded.xlsx.writeBuffer());
  assert.match(roundTripped.get('xl/worksheets/sheet1.xml'), /algorithmName="SHA-512"/);
});

test('XlsxReader round-trips workbook values, styles, and worksheet features', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Imported', { state: 'hidden' });
  sheet.columns = [{ header: 'Label', width: 18, hidden: true }, { header: 'Value' }];
  sheet.getCell(1, 1).font = { bold: true };
  sheet.getCell(2, 1).value = 'A & B';
  sheet.getCell(2, 2).value = 8.25;
  sheet.getCell(2, 2).numFmt = '0.00';
  sheet.getCell(3, 1).value = new Date('2025-02-03T00:00:00.000Z');
  sheet.getCell(3, 1).numFmt = 'm/d/yy';
  sheet.getCell(4, 1).value = { formula: '1+2', result: 3 };
  sheet.getCell(4, 2).value = { text: 'Docs', hyperlink: 'https://example.com/docs' };
  sheet.getCell(5, 1).dataValidation = { type: 'list', formulae: ['"One,Two"'], allowBlank: true };
  sheet.getCell(6, 1).value = { richText: [{ text: 'Formatted ', font: { bold: true } }, { text: 'text' }] };
  sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 5, column: 2 } };

  const buffer = await source.xlsx.writeBuffer();
  const loaded = await new XlsxReader().readBuffer(buffer);
  const imported = loaded.getWorksheet('Imported');
  assert.equal(imported.state, 'hidden');
  assert.equal(imported.getCell(2, 1).value, 'A & B');
  assert.equal(imported.getCell(2, 2).value, 8.25);
  assert.equal(imported.getCell(2, 2).numFmt, '0.00');
  assert.equal(imported.getCell(3, 1).value.toISOString(), '2025-02-03T00:00:00.000Z');
  assert.equal(imported.getCell(4, 1).value.formula, '1+2');
  assert.deepEqual(imported.getCell(4, 2).value, { text: 'Docs', hyperlink: 'https://example.com/docs' });
  assert.deepEqual(imported.getCell(6, 1).value, { richText: [{ text: 'Formatted ', font: { bold: true } }, { text: 'text' }] });
  assert.equal(imported.getCell(1, 1).font.bold, true);
  assert.equal(imported.getColumn(1).hidden, true);
  assert.equal(imported.autoFilter.to.row, 5);
  assert.equal(imported.dataValidations[0].validation.type, 'list');
});

test('XlsxReader enforces input size limits and rejects malformed archives', async () => {
  const reader = new XlsxReader();
  await assert.rejects(() => reader.readBuffer(new ArrayBuffer(2), {
    maxInputBytes: 1,
    maxEntries: 10,
    maxEntryUncompressedBytes: 100,
    maxTotalUncompressedBytes: 100,
    maxCompressionRatio: 10,
    maxWorksheets: 2,
    maxRows: 10,
    maxCells: 10,
    maxSharedStringBytes: 100,
  }), ResourceLimitError);
  await assert.rejects(() => reader.readBuffer(new ArrayBuffer(32)), InvalidWorkbookError);

  const workbook = new Workbook();
  workbook.addWorksheet('Data').addRow(['one', 'two']);
  const workbookBuffer = await workbook.xlsx.writeBuffer();
  await assert.rejects(
    () => reader.readBuffer(workbookBuffer, { ...DEFAULT_ARCHIVE_LIMITS, maxCells: 1 }),
    ResourceLimitError
  );
});

test('assertSafeXlsx validates ZIP metadata without extracting entries', async () => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').addRow(['safe workbook']);
  const buffer = await workbook.xlsx.writeBuffer();

  await assert.doesNotReject(() => assertSafeXlsx(buffer));
  await assert.rejects(
    () => assertSafeXlsx(buffer, { ...DEFAULT_ARCHIVE_LIMITS, maxTotalUncompressedBytes: 1 }),
    ResourceLimitError
  );
  await assert.rejects(() => assertSafeXlsx(new ArrayBuffer(32)), InvalidWorkbookError);
});

test('safe XML parser decodes XML entities and rejects DTDs, unknown entities, and malformed nesting', () => {
  const parsed = parseSafeXml('<root><value>A &amp; B</value></root>');
  assert.equal(parsed.children[0].text, 'A & B');
  assert.throws(() => parseSafeXml('<!DOCTYPE root [<!ENTITY x "unsafe">]><root/>'), /DTD and entity declarations/);
  assert.throws(() => parseSafeXml('<root>&external;</root>'), /invalid or unsupported entity/);
  assert.throws(() => parseSafeXml('<root><child></root>'), /mismatched closing tag/);
});
