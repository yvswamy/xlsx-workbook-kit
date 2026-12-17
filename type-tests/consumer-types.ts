import { assertSafeXlsx, Workbook, XlsxReader } from 'xlsx-workbook-kit';
import type { ArchiveEntryMetadata, ArchiveLimits, HyperlinkValue, ListDataValidation, WorkbookProperties, WorksheetTabColor } from 'xlsx-workbook-kit';

const workbook = new Workbook();
const properties: WorkbookProperties = { creator: 'Author', created: new Date() };
workbook.properties = properties;
const tabColor: WorksheetTabColor = { theme: 4, tint: 0.25 };
const worksheet = workbook.addWorksheet('Types', { tabColor, showGridLines: false, zoomScale: 125, defaultRowHeight: 22.5, defaultColumnWidth: 18.5 });
worksheet.defaultColumnWidth = 20;
worksheet.defaultColumnWidth = undefined;
worksheet.defaultRowHeight = 18;
workbook.activeWorksheet = worksheet;
workbook.activeWorksheet = 'Types';
workbook.activeWorksheet = worksheet.id;
workbook.activeWorksheet = undefined;
worksheet.zoomScale = 90;
worksheet.showGridLines = true;
worksheet.tabColor = { argb: 'FF4472C4' };
worksheet.tabColor = null;
worksheet.columns = [{ header: 'Name', key: 'name' }];
worksheet.addRow({ name: 'value' });
const link: HyperlinkValue = { text: 'Top', hyperlink: '#Types!A1', tooltip: 'Return to header' };
worksheet.getCell(3, 1).value = link;
worksheet.getCell(2, 1).alignment = { horizontal: 'left', indent: 2 };

const archiveEntry: ArchiveEntryMetadata = { filename: 'xl/workbook.xml', compressedSize: 100, uncompressedSize: 200 };
const archiveLimits: ArchiveLimits | undefined = undefined;
const validation: ListDataValidation = { type: 'list', formulae: ['"Ready,Pending"'] };
const reader = new XlsxReader();

void archiveEntry;
void validation;
void reader.readBuffer(new ArrayBuffer(0), archiveLimits);
void assertSafeXlsx(new ArrayBuffer(0), archiveLimits);
