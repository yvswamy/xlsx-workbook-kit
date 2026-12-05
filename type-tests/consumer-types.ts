import { assertSafeXlsx, Workbook, XlsxReader } from 'xlsx-workbook-kit';
import type { ArchiveEntryMetadata, ArchiveLimits, ListDataValidation } from 'xlsx-workbook-kit';

const workbook = new Workbook();
const worksheet = workbook.addWorksheet('Types');
worksheet.columns = [{ header: 'Name', key: 'name' }];
worksheet.addRow({ name: 'value' });

const archiveEntry: ArchiveEntryMetadata = { filename: 'xl/workbook.xml', compressedSize: 100, uncompressedSize: 200 };
const archiveLimits: ArchiveLimits | undefined = undefined;
const validation: ListDataValidation = { type: 'list', formulae: ['"Ready,Pending"'] };
const reader = new XlsxReader();

void archiveEntry;
void validation;
void reader.readBuffer(new ArrayBuffer(0), archiveLimits);
void assertSafeXlsx(new ArrayBuffer(0), archiveLimits);
