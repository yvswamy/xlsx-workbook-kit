import test from 'node:test';
import assert from 'node:assert/strict';
import { ResourceLimitError, InvalidWorkbookError, validateArchiveEntries, validateArchiveEntryName } from '../dist/index.js';

test('archive policy rejects duplicate and unsafe ZIP entry names', () => {
  assert.throws(() => validateArchiveEntryName('../xl/workbook.xml'), InvalidWorkbookError);
  assert.throws(
    () => validateArchiveEntries([
      { filename: 'xl/workbook.xml', compressedSize: 10, uncompressedSize: 20 },
      { filename: 'xl/workbook.xml', compressedSize: 10, uncompressedSize: 20 },
    ]),
    InvalidWorkbookError
  );
});

test('archive policy checks declared expanded size and compression ratio before extraction', () => {
  assert.throws(
    () => validateArchiveEntries([{ filename: 'xl/worksheets/sheet1.xml', compressedSize: 1, uncompressedSize: 50_000_000 }]),
    ResourceLimitError
  );
  assert.throws(
    () => validateArchiveEntries([{ filename: 'xl/worksheets/sheet1.xml', compressedSize: 1, uncompressedSize: 500 }]),
    ResourceLimitError
  );
});
