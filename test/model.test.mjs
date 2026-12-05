import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, cellValueToText, columnNumberToLetters } from '../dist/index.js';

test('workbook adds worksheets and resolves names case-insensitively', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  assert.equal(workbook.getWorksheet('data'), sheet);
  assert.equal(workbook.getWorksheet(1), sheet);
  assert.throws(() => workbook.addWorksheet('data'), /already exists/i);
});

test('worksheet stores cells sparsely and computes Excel addresses', () => {
  const worksheet = new Workbook().addWorksheet('Data');
  const cell = worksheet.getCell(3, 28);
  cell.value = 'value';
  assert.equal(cell.address, 'AB3');
  assert.equal(worksheet.rowCount, 3);
  assert.equal(worksheet.columnCount, 28);
});

test('cell text handles rich text, formula results, hyperlinks, and blanks', () => {
  assert.equal(cellValueToText({ richText: [{ text: 'Hello ' }, { text: 'world' }] }), 'Hello world');
  assert.equal(cellValueToText({ formula: '1+2', result: 3 }), '3');
  assert.equal(cellValueToText({ formula: '1+2' }), '');
  assert.equal(cellValueToText({ text: 'Open', hyperlink: 'https://example.com' }), 'Open');
  assert.equal(cellValueToText(null), '');
});

test('worksheet model exposes formatting, visibility, filters, validation, and lock state', () => {
  const worksheet = new Workbook().addWorksheet('Data', { state: 'veryHidden' });
  const header = worksheet.getRow(1);
  header.font = { bold: true };
  header.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD3D3D3' } };
  header.alignment = { vertical: 'middle', horizontal: 'left' };
  header.getCell(1).protection = { locked: true };
  worksheet.getCell(2, 1).protection = { locked: false };
  worksheet.getCell(2, 2).dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ["'Options'!$A$1:$A$20"],
    showErrorMessage: true,
    errorStyle: 'stop',
    errorTitle: 'Invalid choice',
    error: 'Please select a listed value',
  };
  worksheet.getColumn(2).hidden = true;
  worksheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 20, column: 2 } };
  worksheet.protection = { selectLockedCells: true, selectUnlockedCells: true, autoFilter: true, sort: true };

  assert.equal(worksheet.state, 'veryHidden');
  assert.equal(header.font?.bold, true);
  assert.equal(worksheet.getCell(2, 1).protection.locked, false);
  assert.equal(worksheet.getCell(2, 2).dataValidation?.type, 'list');
  assert.equal(worksheet.getColumn(2).hidden, true);
  assert.equal(worksheet.autoFilter?.to.row, 20);
});

test('column letters and worksheet names are validated', () => {
  assert.equal(columnNumberToLetters(16_384), 'XFD');
  assert.throws(() => columnNumberToLetters(0), /Column must be/);
  assert.throws(() => new Workbook().addWorksheet('bad/name'), /invalid character/i);
});
