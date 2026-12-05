import { TextReader, Uint8ArrayWriter, ZipWriter } from '@zip.js/zip.js';
import { ValidationError, UnsupportedFeatureError } from '../errors.js';
import type { CellFont, CellValue, DataValidation, FormulaValue, HyperlinkValue, RichTextValue, WorksheetProtectionOptions } from '../types.js';
import type { ArchiveLimits } from '../security/archive-policy.js';
import { Worksheet } from '../model/worksheet.js';
import type { Workbook } from '../model/workbook.js';
import { Cell, columnNumberToLetters } from '../model/cell.js';
import { StyleRegistry } from './style-registry.js';

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

interface WorksheetPart {
  xml: string;
  relationships?: string;
}

interface HyperlinkRelationship {
  id: string;
  target: string;
}

/** XLSX serialization and workbook read/write operations. */
export class XlsxWriter {
  constructor(private readonly workbook: Workbook) {}

  async writeBuffer(): Promise<ArrayBuffer> {
    const worksheets = this.workbook.worksheets;
    if (worksheets.length === 0) throw new ValidationError('An XLSX workbook must contain at least one worksheet.');
    const styles = collectStyles(worksheets);

    const zipWriter = new ZipWriter(new Uint8ArrayWriter(), { level: 6 });
    const addText = (path: string, content: string) => zipWriter.add(path, new TextReader(content));

    await addText('[Content_Types].xml', createContentTypes(worksheets.length));
    await addText('_rels/.rels', createRootRelationships());
    await addText('xl/workbook.xml', createWorkbookXml(worksheets));
    await addText('xl/_rels/workbook.xml.rels', createWorkbookRelationships(worksheets.length));
    await addText('xl/styles.xml', styles.toXml());

    for (const worksheet of worksheets) {
      const part = await createWorksheetPart(worksheet, styles);
      await addText(`xl/worksheets/sheet${worksheet.id}.xml`, part.xml);
      if (part.relationships) {
        await addText(`xl/worksheets/_rels/sheet${worksheet.id}.xml.rels`, part.relationships);
      }
    }

    const bytes = await zipWriter.close();
    return bytes.slice().buffer;
  }

  async load(input: ArrayBuffer, limits?: ArchiveLimits): Promise<void> {
    const { XlsxReader } = await import('./xlsx-reader.js');
    const loadedWorkbook = await new XlsxReader().readBuffer(input, limits);
    this.workbook.replaceWith(loadedWorkbook);
  }
}

function createContentTypes(worksheetCount: number): string {
  const sheets = Array.from({ length: worksheetCount }, (_, index) =>
    `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
  ).join('');
  return xmlDocument(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets}</Types>`);
}

function createRootRelationships(): string {
  return xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
}

function createWorkbookXml(worksheets: readonly Worksheet[]): string {
  const sheets = worksheets.map(worksheet => {
    const state = worksheet.state === 'visible' ? '' : ` state="${worksheet.state}"`;
    return `<sheet name="${escapeXmlAttribute(worksheet.name)}" sheetId="${worksheet.id}"${state} r:id="rId${worksheet.id}"/>`;
  }).join('');
  return xmlDocument(`<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><bookViews><workbookView/></bookViews><sheets>${sheets}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
}

function createWorkbookRelationships(worksheetCount: number): string {
  const sheets = Array.from({ length: worksheetCount }, (_, index) =>
    `<Relationship Id="rId${index + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
  ).join('');
  return xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}">${sheets}<Relationship Id="rId${worksheetCount + 1}" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>`);
}

function collectStyles(worksheets: readonly Worksheet[]): StyleRegistry {
  const styles = new StyleRegistry();
  for (const worksheet of worksheets) {
    for (const column of worksheet.columnsList) styles.register(column.style);
    worksheet.eachRow(row => {
      styles.register(row.style);
      row.eachCell(cell => styles.register(cell.style));
    }, true);
  }
  return styles;
}

async function createWorksheetPart(worksheet: Worksheet, styles: StyleRegistry): Promise<WorksheetPart> {
  const rows: string[] = [];
  const relationships: HyperlinkRelationship[] = [];
  const hyperlinks: string[] = [];
  const validations = new Map<string, DataValidation>();
  for (const item of worksheet.dataValidations) validations.set(item.address, item.validation);

  worksheet.eachRow((row, rowNumber) => {
    const cells: string[] = [];
    row.eachCell(cell => {
      cells.push(serializeCell(cell, styles.register(effectiveCellStyle(cell.style, row.style)), relationships, hyperlinks));
      if (cell.dataValidation) validations.set(cell.address, cell.dataValidation);
    });
    const rowStyle = styles.register(row.style);
    if (cells.length > 0 || rowStyle > 0) {
      const styleAttrs = rowStyle > 0 ? ` s="${rowStyle}" customFormat="1"` : '';
      rows.push(`<row r="${rowNumber}"${styleAttrs}>${cells.join('')}</row>`);
    }
  }, true);

  const sheetData = `<sheetData>${rows.join('')}</sheetData>`;
  const cols = worksheet.columnsList.length > 0
    ? `<cols>${worksheet.columnsList.map(column => {
      const styleId = styles.register(column.style);
      const width = column.width > 0 ? ` width="${formatNumber(column.width)}" customWidth="1"` : '';
      const hidden = column.hidden ? ' hidden="1"' : '';
      const style = styleId > 0 ? ` style="${styleId}"` : '';
      return `<col min="${column.number}" max="${column.number}"${width}${hidden}${style}/>`;
    }).join('')}</cols>`
    : '';
  const protection = worksheet.protection ? await serializeWorksheetProtection(worksheet.protection) : '';
  const autoFilter = worksheet.autoFilter
    ? `<autoFilter ref="${cellAddress(worksheet.autoFilter.from.row, worksheet.autoFilter.from.column)}:${cellAddress(worksheet.autoFilter.to.row, worksheet.autoFilter.to.column)}"/>`
    : '';
  const dataValidations = serializeDataValidations(validations);
  const hyperlinkPart = hyperlinks.length > 0 ? `<hyperlinks>${hyperlinks.join('')}</hyperlinks>` : '';
  const sheetViews = createSheetViews(worksheet);
  const xml = xmlDocument(`<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}">${sheetViews}<sheetFormatPr defaultRowHeight="${formatNumber(worksheet.defaultRowHeight)}"/>${cols}${sheetData}${protection}${autoFilter}${dataValidations}${hyperlinkPart}</worksheet>`);
  const rels = relationships.length > 0
    ? xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}">${relationships.map(item => `<Relationship Id="${item.id}" Type="${REL_NS}/hyperlink" Target="${escapeXmlAttribute(item.target)}" TargetMode="External"/>`).join('')}</Relationships>`)
    : undefined;
  return rels === undefined ? { xml } : { xml, relationships: rels };
}

function effectiveCellStyle(cellStyle: Cell['style'], rowStyle: Cell['style']): Cell['style'] {
  const style = { ...rowStyle, ...cellStyle };
  // Locked cells are the default in Excel. Avoid emitting an explicit cell style for
  // this default so row formatting can apply to cells created before the row was styled.
  if (style.protection?.locked === true && Object.keys(style).length === 1) delete style.protection;
  return style;
}

function serializeCell(cell: Cell, styleId: number, relationships: HyperlinkRelationship[], hyperlinks: string[]): string {
  const value = cell.value;
  const style = styleId > 0 ? ` s="${styleId}"` : '';
  if (value === null) return `<c r="${cell.address}"${style}/>`;

  if (typeof value === 'string') return inlineStringCell(cell, value, style);
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new ValidationError(`Cell ${cell.address} contains a non-finite number.`);
    return `<c r="${cell.address}"${style}><v>${formatNumber(value)}</v></c>`;
  }
  if (typeof value === 'boolean') return `<c r="${cell.address}"${style} t="b"><v>${value ? 1 : 0}</v></c>`;
  if (value instanceof Date) return `<c r="${cell.address}"${style}><v>${formatNumber(dateToExcelSerial(value))}</v></c>`;
  if (isFormula(value)) return serializeFormula(cell, value, style);
  if (isHyperlink(value)) {
    const relationshipId = `rId${relationships.length + 1}`;
    relationships.push({ id: relationshipId, target: value.hyperlink });
    const tooltip = value.tooltip ? ` tooltip="${escapeXmlAttribute(value.tooltip)}"` : '';
    hyperlinks.push(`<hyperlink ref="${cell.address}" r:id="${relationshipId}"${tooltip}/>`);
    return inlineStringCell(cell, value.text, style);
  }
  if (isRichText(value)) {
    const runs = value.richText.map(run => `<r>${run.font ? serializeRichTextFont(run.font) : ''}<t${preserveSpace(run.text)}>${escapeXmlText(run.text)}</t></r>`).join('');
    return `<c r="${cell.address}"${style} t="inlineStr"><is>${runs}</is></c>`;
  }
  return `<c r="${cell.address}"${style} t="e"><v>${escapeXmlText(value.error)}</v></c>`;
}

function serializeFormula(cell: Cell, value: FormulaValue, style: string): string {
  if (value.sharedFormula !== undefined || value.shareType !== undefined || value.ref !== undefined) {
    throw new UnsupportedFeatureError(`Shared or array formulas are not supported yet (cell ${cell.address}).`);
  }
  const formula = value.formula.startsWith('=') ? value.formula.slice(1) : value.formula;
  if (typeof value.result === 'string') return `<c r="${cell.address}"${style} t="str"><f>${escapeXmlText(formula)}</f><v>${escapeXmlText(value.result)}</v></c>`;
  if (typeof value.result === 'boolean') return `<c r="${cell.address}"${style} t="b"><f>${escapeXmlText(formula)}</f><v>${value.result ? 1 : 0}</v></c>`;
  if (value.result instanceof Date) return `<c r="${cell.address}"${style}><f>${escapeXmlText(formula)}</f><v>${formatNumber(dateToExcelSerial(value.result))}</v></c>`;
  if (typeof value.result === 'number') {
    if (!Number.isFinite(value.result)) throw new ValidationError(`Formula result at ${cell.address} is not finite.`);
    return `<c r="${cell.address}"${style}><f>${escapeXmlText(formula)}</f><v>${formatNumber(value.result)}</v></c>`;
  }
  return `<c r="${cell.address}"${style}><f>${escapeXmlText(formula)}</f></c>`;
}

function inlineStringCell(cell: Cell, text: string, style: string): string {
  return `<c r="${cell.address}"${style} t="inlineStr"><is><t${preserveSpace(text)}>${escapeXmlText(text)}</t></is></c>`;
}

function serializeRichTextFont(font: CellFont): string {
  const parts: string[] = [];
  if (font.bold) parts.push('<b/>');
  if (font.italic) parts.push('<i/>');
  if (font.underline) parts.push(`<u${font.underline === true || font.underline === 'single' ? '' : ` val="${font.underline}"`}/>`);
  if (font.size !== undefined) parts.push(`<sz val="${formatNumber(font.size)}"/>`);
  if (font.color) {
    const color = font.color.argb !== undefined ? ` rgb="${escapeXmlAttribute(font.color.argb)}"`
      : font.color.theme !== undefined ? ` theme="${font.color.theme}"`
        : font.color.indexed !== undefined ? ` indexed="${font.color.indexed}"` : '';
    parts.push(`<color${color}/>`);
  }
  if (font.name) parts.push(`<rFont val="${escapeXmlAttribute(font.name)}"/>`);
  return parts.length > 0 ? `<rPr>${parts.join('')}</rPr>` : '';
}

function createSheetViews(worksheet: Worksheet): string {
  const freeze = worksheet.freezePanes;
  if (!freeze) return '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
  const rows = freeze.rows ?? 0;
  const columns = freeze.columns ?? 0;
  if (!Number.isInteger(rows) || rows < 0 || rows > 1_048_575) {
    throw new ValidationError('Frozen row count must be an integer from 0 to 1048575.');
  }
  if (!Number.isInteger(columns) || columns < 0 || columns > 16_383) {
    throw new ValidationError('Frozen column count must be an integer from 0 to 16383.');
  }
  if (rows === 0 && columns === 0) return '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';
  const paneName = rows > 0 && columns > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight';
  const topLeft = cellAddress(rows + 1, columns + 1);
  const xSplit = columns > 0 ? ` xSplit="${columns}"` : '';
  const ySplit = rows > 0 ? ` ySplit="${rows}"` : '';
  return `<sheetViews><sheetView workbookViewId="0"><pane${xSplit}${ySplit} topLeftCell="${topLeft}" activePane="${paneName}" state="frozen"/><selection pane="${paneName}" activeCell="${topLeft}" sqref="${topLeft}"/></sheetView></sheetViews>`;
}

function serializeDataValidations(validations: Map<string, DataValidation>): string {
  if (validations.size === 0) return '';
  const items = [...validations].map(([address, validation]) => {
    if (validation.type !== 'list') validateConstraintValidation(validation, address);
    const attrs = [
      `type="${validation.type}"`,
      validation.type !== 'list' ? `operator="${validation.operator}"` : '',
      validation.allowBlank ? 'allowBlank="1"' : '',
      validation.showInputMessage ? 'showInputMessage="1"' : '',
      validation.showErrorMessage ? 'showErrorMessage="1"' : '',
      validation.errorStyle ? `errorStyle="${validation.errorStyle}"` : '',
      validation.errorTitle ? `errorTitle="${escapeXmlAttribute(validation.errorTitle)}"` : '',
      validation.error ? `error="${escapeXmlAttribute(validation.error)}"` : '',
      validation.promptTitle ? `promptTitle="${escapeXmlAttribute(validation.promptTitle)}"` : '',
      validation.prompt ? `prompt="${escapeXmlAttribute(validation.prompt)}"` : '',
      `sqref="${escapeXmlAttribute(address)}"`,
    ].filter(Boolean).join(' ');
    const formulas = validation.formulae.map((formula, index) =>
      `<formula${index + 1}>${escapeXmlText(formula.startsWith('=') ? formula.slice(1) : formula)}</formula${index + 1}>`
    ).join('');
    return `<dataValidation ${attrs}>${formulas}</dataValidation>`;
  }).join('');
  return `<dataValidations count="${validations.size}">${items}</dataValidations>`;
}

function validateConstraintValidation(validation: Exclude<DataValidation, { type: 'list' }>, address: string): void {
  const needsTwo = validation.operator === 'between' || validation.operator === 'notBetween';
  const expectedCount = needsTwo ? 2 : 1;
  if (validation.formulae.length !== expectedCount || validation.formulae.some(formula => typeof formula !== 'string' || formula.trim() === '')) {
    throw new ValidationError(`Validation at ${address} requires ${expectedCount} non-empty formula value${expectedCount === 1 ? '' : 's'}.`);
  }
}

async function serializeWorksheetProtection(protection: WorksheetProtectionOptions): Promise<string> {
  const attrs = ['sheet="1"'];
  if (protection.selectLockedCells === false) attrs.push('selectLockedCells="1"');
  if (protection.selectUnlockedCells === false) attrs.push('selectUnlockedCells="1"');
  for (const flag of ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables'] as const) {
    if (protection[flag]) attrs.push(`${flag}="0"`);
  }
  const hasStoredPasswordHash = Boolean(protection.algorithmName || protection.hashValue || protection.saltValue || protection.spinCount !== undefined);
  if (hasStoredPasswordHash) {
    if (!protection.algorithmName || !protection.hashValue || !protection.saltValue || protection.spinCount === undefined) {
      throw new ValidationError('Worksheet protection hash metadata is incomplete.');
    }
    if (!Number.isSafeInteger(protection.spinCount) || protection.spinCount < 0) throw new ValidationError('Worksheet protection spinCount must be a non-negative integer.');
    attrs.push(`algorithmName="${escapeXmlAttribute(protection.algorithmName)}"`, `hashValue="${escapeXmlAttribute(protection.hashValue)}"`, `saltValue="${escapeXmlAttribute(protection.saltValue)}"`, `spinCount="${protection.spinCount}"`);
  } else if (protection.password) {
    if (!globalThis.crypto?.subtle) throw new UnsupportedFeatureError('Password-protected worksheets require Web Crypto support.');
    const salt = globalThis.crypto.getRandomValues(new Uint8Array(16));
    const saltValue = toBase64(salt);
    const hashValue = await hashPassword(protection.password, salt, 100_000);
    attrs.push('algorithmName="SHA-512"', `hashValue="${hashValue}"`, `saltValue="${saltValue}"`, 'spinCount="100000"');
  }
  return `<sheetProtection ${attrs.join(' ')}/>`;
}

async function hashPassword(password: string, salt: Uint8Array, spinCount: number): Promise<string> {
  const passwordBytes = new Uint8Array(password.length * 2);
  for (let index = 0; index < password.length; index += 1) {
    const codeUnit = password.charCodeAt(index);
    passwordBytes[index * 2] = codeUnit & 0xff;
    passwordBytes[index * 2 + 1] = codeUnit >>> 8;
  }
  const initial = new Uint8Array(salt.length + passwordBytes.length);
  initial.set(salt);
  initial.set(passwordBytes, salt.length);
  let hash = new Uint8Array(await globalThis.crypto.subtle.digest('SHA-512', initial));
  for (let index = 0; index < spinCount; index += 1) {
    const data = new Uint8Array(hash.length + 4);
    data.set(hash);
    new DataView(data.buffer).setUint32(hash.length, index, true);
    hash = new Uint8Array(await globalThis.crypto.subtle.digest('SHA-512', data));
  }
  return toBase64(hash);
}

function toBase64(bytes: Uint8Array): string {
  let binary = '';
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary);
}

function cellAddress(row: number, column: number): string {
  return `${columnNumberToLetters(column)}${row}`;
}

function dateToExcelSerial(value: Date): number {
  if (!Number.isFinite(value.getTime())) throw new ValidationError('Workbook contains an invalid Date value.');
  return (value.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
}

function formatNumber(value: number): string {
  return Object.is(value, -0) ? '0' : String(value);
}

function preserveSpace(value: string): string {
  return /^\s|\s$/.test(value) ? ' xml:space="preserve"' : '';
}

function escapeXmlText(value: string): string {
  for (const character of value) {
    const codePoint = character.codePointAt(0)!;
    const isAllowed = codePoint === 0x9 || codePoint === 0xa || codePoint === 0xd ||
      (codePoint >= 0x20 && codePoint <= 0xd7ff) ||
      (codePoint >= 0xe000 && codePoint <= 0xfffd) ||
      (codePoint >= 0x10000 && codePoint <= 0x10ffff);
    if (!isAllowed) throw new ValidationError('Workbook text contains a character that is not allowed in XML.');
  }
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function escapeXmlAttribute(value: string): string {
  return escapeXmlText(value).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function xmlDocument(content: string): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${content}`;
}

function isFormula(value: CellValue): value is FormulaValue {
  return typeof value === 'object' && value !== null && 'formula' in value;
}

function isHyperlink(value: CellValue): value is HyperlinkValue {
  return typeof value === 'object' && value !== null && 'hyperlink' in value;
}

function isRichText(value: CellValue): value is RichTextValue {
  return typeof value === 'object' && value !== null && 'richText' in value;
}
