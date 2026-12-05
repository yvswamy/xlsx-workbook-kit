import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '../dist/index.js';

test('generic workbook API supports keyed rows, worksheet protection, and loading into an existing workbook', async () => {
  const source = new Workbook();
  const sheet = source.addWorksheet('Records');
  sheet.columns = [
    { header: 'Name', key: 'name' },
    { header: 'Status', key: 'status' },
  ];
  sheet.addRow({ name: 'Example', status: 'Ready' });
  await sheet.protect('test-password', { autoFilter: true });

  const buffer = await source.xlsx.writeBuffer();
  const target = new Workbook();
  target.addWorksheet('Temporary');
  await target.xlsx.load(buffer);

  assert.deepEqual(target.worksheets.map(item => item.name), ['Records']);
  assert.equal(target.getWorksheet('Records').getCell(2, 1).value, 'Example');
  assert.equal(target.getWorksheet('Records').getCell(2, 2).value, 'Ready');
  assert.equal(target.getWorksheet('Records').protection.autoFilter, true);

  target.getWorksheet('Records').unprotect();
  assert.equal(target.getWorksheet('Records').protection, null);
});
