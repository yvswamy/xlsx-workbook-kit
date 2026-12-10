import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../dist/index.js';

const tinyPng = new Uint8Array(Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/9vcAAAAASUVORK5CYII=',
  'base64',
));

test('merged cells, tables, conditional formatting, images, and notes round-trip through XLSX', async () => {
  const workbook = new Workbook();
  const worksheet = workbook.addWorksheet('Advanced');

  worksheet.addRow(['Product', 'Quantity']);
  worksheet.addRow(['Notebook', 4]);
  worksheet.addTable({
    name: 'InventoryTable',
    ref: 'A1:B2',
    columns: ['Product', 'Quantity'],
    style: { name: 'TableStyleMedium2', showRowStripes: true },
  });

  worksheet.mergeCells('D1:E1');
  worksheet.getCell(1, 4).value = 'Report title';
  worksheet.addConditionalFormatting({
    range: 'B2:B2',
    type: 'cellIs',
    operator: 'greaterThan',
    formula: '3',
    style: { font: { bold: true, color: { argb: 'FFFF0000' } }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCCCC' } } },
    stopIfTrue: true,
  });
  worksheet.addImage({ data: tinyPng, extension: 'png', range: 'F1:G2' });
  worksheet.getCell(1, 8).note = { text: 'Review this report before sharing.', author: 'Veera' };

  const buffer = await workbook.xlsx.writeBuffer();
  const loaded = new Workbook();
  await loaded.xlsx.load(buffer);
  const result = loaded.getWorksheet('Advanced');

  assert.deepEqual(result.mergedCells, ['D1:E1']);
  assert.equal(result.tables[0].name, 'InventoryTable');
  assert.equal(result.tables[0].ref, 'A1:B2');
  assert.equal(result.tables[0].columns[1].name, 'Quantity');
  assert.equal(result.tables[0].style.showRowStripes, true);
  assert.equal(result.conditionalFormatting[0].type, 'cellIs');
  assert.deepEqual(result.conditionalFormatting[0].formula, ['3']);
  assert.equal(result.conditionalFormatting[0].style.font.bold, true);
  assert.equal(result.conditionalFormatting[0].stopIfTrue, true);
  assert.equal(result.images[0].extension, 'png');
  assert.equal(result.images[0].range, 'F1:G2');
  assert.deepEqual(result.images[0].data, tinyPng);
  assert.deepEqual(result.getCell(1, 8).note, { text: 'Review this report before sharing.', author: 'Veera' });
});

test('new feature APIs reject invalid ranges, names, rules, and image data', () => {
  const worksheet = new Workbook().addWorksheet('Validation');
  assert.throws(() => worksheet.mergeCells('B2:A1'), /ordered/i);
  assert.throws(() => worksheet.addTable({ name: 'A1', ref: 'A1:B2', columns: ['A', 'B'] }), /Table name/);
  assert.throws(() => worksheet.addConditionalFormatting({ range: 'A1:A2', type: 'cellIs', operator: 'between', formula: ['1'], style: { font: { bold: true } } }), /requires 2/);
  assert.throws(() => worksheet.addImage({ data: new Uint8Array([1, 2, 3]), extension: 'png', range: 'A1:B2' }), /bytes do not match/i);
  assert.throws(() => { worksheet.getCell(1, 1).note = { text: 'note', author: 'x'.repeat(256) }; }, /author/i);
});
