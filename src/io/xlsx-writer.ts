import { TextReader, Uint8ArrayReader, Uint8ArrayWriter, ZipWriter } from '@zip.js/zip.js';
import { ResourceLimitError, ValidationError, UnsupportedFeatureError } from '../errors.js';
import type { CellFont, CellValue, ConditionalFormattingRule, DataValidation, FormulaValue, HyperlinkValue, RichTextValue, WorksheetProtectionOptions } from '../types.js';
import type { ArchiveLimits } from '../security/archive-policy.js';
import { DEFAULT_ROW_HEIGHT, Worksheet } from '../model/worksheet.js';
import type { Workbook } from '../model/workbook.js';
import { Cell, columnNumberToLetters } from '../model/cell.js';
import { colorXml, StyleRegistry } from './style-registry.js';

const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

interface PropertyPart {
  path: string;
  contentType: string;
  relationship: string;
  xml: string;
}

function createPropertyParts(properties: Workbook['properties']): PropertyPart[] {
  if (!properties || typeof properties !== 'object' || Array.isArray(properties)) {
    throw new ValidationError('Workbook properties must be an object.');
  }
  function text(tag: string, value?: string): string {
    if (value === undefined) return '';
    if (typeof value !== 'string') throw new ValidationError(`Workbook property ${tag} must be a string.`);
    return `<${tag}>${escapeXmlText(value).replace(/\r/g, '&#13;')}</${tag}>`;
  }

  const parts: PropertyPart[] = [];
  let core = '';
  for (const key of ['creator', 'title', 'subject', 'description'] as const) core += text(`dc:${key}`, properties[key]);
  for (const key of ['lastModifiedBy', 'keywords', 'category'] as const) core += text(`cp:${key}`, properties[key]);
  for (const key of ['created', 'modified'] as const) {
    const date = properties[key];
    if (date === undefined) continue;
    if (!(date instanceof Date) || !Number.isFinite(date.getTime()) || date.getUTCFullYear() < 1 || date.getUTCFullYear() > 9999) {
      throw new ValidationError(`Workbook property ${key} must be a valid Date in years 0001–9999.`);
    }
    core += `<dcterms:${key} xsi:type="dcterms:W3CDTF">${date.toISOString()}</dcterms:${key}>`;
  }
  if (core) parts.push({
    path: 'docProps/core.xml',
    contentType: 'application/vnd.openxmlformats-package.core-properties+xml',
    relationship: `${PACKAGE_REL_NS}/metadata/core-properties`,
    xml: xmlDocument(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${core}</cp:coreProperties>`),
  });
  if (properties.company !== undefined) parts.push({
    path: 'docProps/app.xml',
    contentType: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
    relationship: `${REL_NS}/extended-properties`,
    xml: xmlDocument(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">${text('Company', properties.company)}</Properties>`),
  });
  return parts;
}

interface WorksheetPart {
  xml: string;
  relationships?: string;
  tables: Array<{ path: string; xml: string }>;
  drawings: Array<{ path: string; xml: string; relationships: string; media: Array<{ path: string; data: Uint8Array }> }>;
  notes: Array<{ commentsPath: string; commentsXml: string; vmlPath: string; vmlXml: string }>;
}

interface WorksheetRelationship {
  id: string;
  target: string;
  type: string;
  targetMode?: string;
}

/** XLSX serialization and workbook read/write operations. */
export class XlsxWriter {
  constructor(private readonly workbook: Workbook) {}

  async writeBuffer(): Promise<ArrayBuffer> {
    const worksheets = this.workbook.worksheets;
    if (worksheets.length === 0) throw new ValidationError('An XLSX workbook must contain at least one worksheet.');
    const imageIds = new Set<number>();
    for (const worksheet of worksheets) {
      for (const image of worksheet.images) {
        if (!Number.isInteger(image.id) || image.id < 1 || imageIds.has(image.id)) throw new ValidationError(`Image ID must be a unique positive integer: ${image.id}.`);
        imageIds.add(image.id);
        if (!(image.data instanceof Uint8Array) || image.data.byteLength === 0 || image.data.byteLength > 25 * 1024 * 1024) throw new ResourceLimitError(`Image ${image.id} must contain between 1 byte and 25 MiB of image data.`);
        if (image.extension !== 'png' && image.extension !== 'jpeg') throw new ValidationError(`Unsupported image extension: ${image.extension}.`);
        if (!hasValidImageSignature(image.data, image.extension)) throw new ValidationError(`Image ${image.id} bytes do not match the ${image.extension} format.`);
        imageRangeAnchors(image.range);
      }
    }
    const totalImageBytes = worksheets.reduce((total, worksheet) => total + worksheet.images.reduce((sheetTotal, image) => sheetTotal + image.data.byteLength, 0), 0);
    if (totalImageBytes > 50 * 1024 * 1024) throw new ResourceLimitError('Images in the workbook exceed the 50 MiB total image limit.');
    const styles = collectStyles(worksheets);

    const properties = createPropertyParts(this.workbook.properties);
    const zipWriter = new ZipWriter(new Uint8ArrayWriter(), { level: 6 });
    const addText = (path: string, content: string) => zipWriter.add(path, new TextReader(content));

    const tables = worksheets.flatMap(worksheet => worksheet.tables);
    const imageExtensions = [...new Set(worksheets.flatMap(worksheet => worksheet.images.map(image => image.extension)))];
    const drawingWorksheetIds = worksheets.filter(worksheet => worksheet.images.length > 0).map(worksheet => worksheet.id);
    const noteWorksheetIds = worksheets.filter(worksheet => {
      let found = false;
      worksheet.eachCell(cell => { if (cell.note) found = true; });
      return found;
    }).map(worksheet => worksheet.id);
    await addText('[Content_Types].xml', createContentTypes(worksheets.length, tables.map(table => table.id), drawingWorksheetIds, imageExtensions, noteWorksheetIds, properties));
    await addText('_rels/.rels', createRootRelationships(properties));
    for (const part of properties) await addText(part.path, part.xml);
    await addText('xl/workbook.xml', createWorkbookXml(worksheets, this.workbook.activeWorksheet));
    await addText('xl/_rels/workbook.xml.rels', createWorkbookRelationships(worksheets.length));
    await addText('xl/styles.xml', styles.toXml());

    for (const worksheet of worksheets) {
      const part = await createWorksheetPart(worksheet, styles);
      await addText(`xl/worksheets/sheet${worksheet.id}.xml`, part.xml);
      if (part.relationships) {
        await addText(`xl/worksheets/_rels/sheet${worksheet.id}.xml.rels`, part.relationships);
      }
      for (const table of part.tables) await addText(table.path, table.xml);
      for (const drawing of part.drawings) {
        await addText(drawing.path, drawing.xml);
        await addText(`xl/drawings/_rels/drawing${worksheet.id}.xml.rels`, drawing.relationships);
        for (const media of drawing.media) await zipWriter.add(media.path, new Uint8ArrayReader(media.data));
      }
      for (const noteParts of part.notes) {
        await addText(noteParts.commentsPath, noteParts.commentsXml);
        await addText(noteParts.vmlPath, noteParts.vmlXml);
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

function createContentTypes(worksheetCount: number, tableIds: readonly number[], drawingWorksheetIds: readonly number[], imageExtensions: readonly string[], noteWorksheetIds: readonly number[], properties: PropertyPart[]): string {
  const propertyOverrides = properties.map(part => `<Override PartName="/${part.path}" ContentType="${part.contentType}"/>`).join('');
  const sheets = Array.from({ length: worksheetCount }, (_, index) =>
    `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
  ).join('');
  const tableOverrides = tableIds.map(id => `<Override PartName="/xl/tables/table${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join('');
  const drawingOverrides = drawingWorksheetIds.map(id => `<Override PartName="/xl/drawings/drawing${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`).join('');
  const imageDefaults = imageExtensions.map(extension => `<Default Extension="${extension}" ContentType="image/${extension === 'jpeg' ? 'jpeg' : extension}"/>`).join('');
  const noteOverrides = noteWorksheetIds.map(id => `<Override PartName="/xl/comments${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`).join('');
  const vmlDefault = noteWorksheetIds.length > 0 ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' : '';
  return xmlDocument(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${imageDefaults}${vmlDefault}<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets}${tableOverrides}${drawingOverrides}${noteOverrides}${propertyOverrides}</Types>`);
}

function createRootRelationships(properties: PropertyPart[]): string {
  const relationships = properties.map((part, index) =>
    `<Relationship Id="rId${index + 2}" Type="${part.relationship}" Target="${part.path}"/>`
  ).join('');
  return xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>${relationships}</Relationships>`);
}

function createWorkbookXml(worksheets: readonly Worksheet[], active: Worksheet | undefined): string {
  const index = active ? worksheets.indexOf(active) : -1;
  const activeTab = index > 0 ? ` activeTab="${index}"` : '';
  const sheets = worksheets.map(worksheet => {
    const state = worksheet.state === 'visible' ? '' : ` state="${worksheet.state}"`;
    return `<sheet name="${escapeXmlAttribute(worksheet.name)}" sheetId="${worksheet.id}"${state} r:id="rId${worksheet.id}"/>`;
  }).join('');
  return xmlDocument(`<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}"><bookViews><workbookView${activeTab}/></bookViews><sheets>${sheets}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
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
    for (const rule of worksheet.conditionalFormatting) styles.registerDifferential(rule.style);
    worksheet.eachRow(row => {
      styles.register(row.style);
      // Register the same combined style used by serializeCell before styles.xml is written.
      row.eachCell(cell => styles.register(effectiveCellStyle(cell.style, row.style)));
    }, true);
  }
  return styles;
}

async function createWorksheetPart(worksheet: Worksheet, styles: StyleRegistry): Promise<WorksheetPart> {
  const rows: string[] = [];
  const relationships: WorksheetRelationship[] = [];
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
      // Excel treats a col record without a width as zero-width.
      const customWidth = column.hasCustomWidth || worksheet.defaultColumnWidth === undefined ? ' customWidth="1"' : '';
      const width = column.width > 0 ? ` width="${formatNumber(column.width)}"${customWidth}` : '';
      const hidden = column.hidden ? ' hidden="1"' : '';
      const style = styleId > 0 ? ` style="${styleId}"` : '';
      return `<col min="${column.number}" max="${column.number}"${width}${hidden}${style}/>`;
    }).join('')}</cols>`
    : '';
  const protection = worksheet.protection ? await serializeWorksheetProtection(worksheet.protection) : '';
  const autoFilter = worksheet.autoFilter
    ? `<autoFilter ref="${cellAddress(worksheet.autoFilter.from.row, worksheet.autoFilter.from.column)}:${cellAddress(worksheet.autoFilter.to.row, worksheet.autoFilter.to.column)}"/>`
    : '';
  const mergeCells = worksheet.mergedCells.length > 0
    ? `<mergeCells count="${worksheet.mergedCells.length}">${worksheet.mergedCells.map(ref => `<mergeCell ref="${escapeXmlAttribute(ref)}"/>`).join('')}</mergeCells>`
    : '';
  const conditionalFormatting = serializeConditionalFormatting(worksheet, styles);
  const dataValidations = serializeDataValidations(validations);
  const hyperlinkPart = hyperlinks.length > 0 ? `<hyperlinks>${hyperlinks.join('')}</hyperlinks>` : '';
  const tableParts = worksheet.tables.map(table => {
    const relationshipId = `rId${relationships.length + 1}`;
    relationships.push({ id: relationshipId, target: `../tables/table${table.id}.xml`, type: `${REL_NS}/table` });
    return `<tablePart r:id="${relationshipId}"/>`;
  });
  const tablePartsXml = tableParts.length > 0 ? `<tableParts count="${tableParts.length}">${tableParts.join('')}</tableParts>` : '';
  const drawings = worksheet.images.length > 0 ? [serializeDrawing(worksheet)] : [];
  const drawingRelationshipId = drawings.length > 0 ? `rId${relationships.length + 1}` : undefined;
  if (drawingRelationshipId) relationships.push({ id: drawingRelationshipId, target: `../drawings/drawing${worksheet.id}.xml`, type: `${REL_NS}/drawing` });
  const drawingXmlRef = drawingRelationshipId ? `<drawing r:id="${drawingRelationshipId}"/>` : '';
  const notes = serializeNotes(worksheet);
  let legacyDrawing = '';
  if (notes.length > 0) {
    const vmlRelationshipId = `rId${relationships.length + 1}`;
    relationships.push({ id: vmlRelationshipId, target: `../drawings/commentsDrawing${worksheet.id}.vml`, type: `${REL_NS}/vmlDrawing` });
    legacyDrawing = `<legacyDrawing r:id="${vmlRelationshipId}"/>`;
    relationships.push({ id: `rId${relationships.length + 1}`, target: `../comments${worksheet.id}.xml`, type: `${REL_NS}/comments` });
  }
  const color = worksheet.tabColor;
  const sheetPr = color ? `<sheetPr>${colorXml('tabColor', color)}</sheetPr>` : '';
  const sheetViews = createSheetViews(worksheet);
  const height = worksheet.defaultRowHeight;
  const customHeight = height === DEFAULT_ROW_HEIGHT ? '' : ' customHeight="1"';
  const zeroHeight = height === 0 ? ' zeroHeight="1"' : '';
  const defaultWidth = worksheet.defaultColumnWidth === undefined ? '' : ` defaultColWidth="${formatNumber(worksheet.defaultColumnWidth)}"`;
  const sheetFormat = `<sheetFormatPr${defaultWidth} defaultRowHeight="${formatNumber(height)}"${customHeight}${zeroHeight}/>`;
  const xml = xmlDocument(`<worksheet xmlns="${MAIN_NS}" xmlns:r="${REL_NS}">${sheetPr}${sheetViews}${sheetFormat}${cols}${sheetData}${protection}${autoFilter}${mergeCells}${conditionalFormatting}${dataValidations}${hyperlinkPart}${drawingXmlRef}${legacyDrawing}${tablePartsXml}</worksheet>`);
  const rels = relationships.length > 0
    ? xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}">${relationships.map(item => `<Relationship Id="${item.id}" Type="${item.type}" Target="${escapeXmlAttribute(item.target)}"${item.targetMode ? ` TargetMode="${item.targetMode}"` : ''}/>`).join('')}</Relationships>`)
    : undefined;
  const tables = worksheet.tables.map(table => ({
    path: `xl/tables/table${table.id}.xml`,
    xml: serializeTable(table),
  }));
  return { xml, ...(rels !== undefined ? { relationships: rels } : {}), tables, drawings, notes };
}

function serializeNotes(worksheet: Worksheet): WorksheetPart['notes'] {
  const cells: Cell[] = [];
  worksheet.eachCell(cell => { if (cell.note) cells.push(cell); });
  if (cells.length === 0) return [];
  cells.sort((a, b) => a.row - b.row || a.column - b.column);
  const authors = [...new Set(cells.map(cell => cell.note!.author ?? 'Author'))];
  const authorIds = new Map(authors.map((author, index) => [author, index]));
  const authorXml = authors.map(author => `<author>${escapeXmlText(author)}</author>`).join('');
  const comments = cells.map(cell => {
    const note = cell.note!;
    if (typeof note.text !== 'string' || note.text.length > 32_767 || (note.author !== undefined && (typeof note.author !== 'string' || note.author.length > 255))) {
      throw new ValidationError(`Cell note at ${cell.address} has invalid text or author metadata.`);
    }
    const authorId = authorIds.get(note.author ?? 'Author')!;
    return `<comment ref="${cell.address}" authorId="${authorId}"><text><t xml:space="preserve">${escapeXmlText(note.text)}</t></text></comment>`;
  }).join('');
  const commentsXml = xmlDocument(`<comments xmlns="${MAIN_NS}"><authors>${authorXml}</authors><commentList>${comments}</commentList></comments>`);
  const shapes = cells.map((cell, index) => {
    const row = cell.row - 1;
    const column = cell.column - 1;
    return `<v:shape id="_x0000_s${1025 + index}" type="#_x0000_t202" style="position:absolute;visibility:hidden;width:108pt;height:59pt" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox><div style="text-align:left"/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${column + 1}, 15, ${row}, 2, ${column + 5}, 15, ${row + 6}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`;
  }).join('');
  const vmlXml = xmlDocument(`<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`);
  return [{ commentsPath: `xl/comments${worksheet.id}.xml`, commentsXml, vmlPath: `xl/drawings/commentsDrawing${worksheet.id}.vml`, vmlXml }];
}

function serializeDrawing(worksheet: Worksheet): WorksheetPart['drawings'][number] {
  const relationships: string[] = [];
  const anchors = worksheet.images.map((image, index) => {
    const relationshipId = `rId${index + 1}`;
    relationships.push(`<Relationship Id="${relationshipId}" Type="${REL_NS}/image" Target="../media/image${image.id}.${image.extension}"/>`);
    const { from, to } = imageRangeAnchors(image.range);
    return `<xdr:twoCellAnchor><xdr:from><xdr:col>${from.column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${from.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${to.column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${to.row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="Image ${image.id}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${relationshipId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
  }).join('');
  const xml = xmlDocument(`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}">${anchors}</xdr:wsDr>`);
  const rels = xmlDocument(`<Relationships xmlns="${PACKAGE_REL_NS}">${relationships.join('')}</Relationships>`);
  return {
    path: `xl/drawings/drawing${worksheet.id}.xml`,
    xml,
    relationships: rels,
    media: worksheet.images.map(image => ({ path: `xl/media/image${image.id}.${image.extension}`, data: image.data })),
  };
}

function imageRangeAnchors(range: string): { from: { row: number; column: number }; to: { row: number; column: number } } {
  const [start, end] = range.split(':');
  const from = imageCellAddress(start!);
  const bottomRight = imageCellAddress(end ?? start!);
  return {
    from: { row: from.row - 1, column: from.column - 1 },
    to: { row: bottomRight.row, column: bottomRight.column },
  };
}

function imageCellAddress(address: string): { row: number; column: number } {
  const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(address);
  if (!match) throw new ValidationError(`Invalid image anchor address: ${address}.`);
  const column = [...match[1]!].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(match[2]);
  if (row > 1_048_576 || column > 16_384) throw new ValidationError(`Image anchor address is outside Excel limits: ${address}.`);
  return { row, column };
}

function hasValidImageSignature(data: Uint8Array, extension: 'png' | 'jpeg'): boolean {
  if (extension === 'png') return data.length >= 8 && data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47 && data[4] === 0x0d && data[5] === 0x0a && data[6] === 0x1a && data[7] === 0x0a;
  return data.length >= 3 && data[0] === 0xff && data[1] === 0xd8 && data[2] === 0xff;
}

function serializeConditionalFormatting(worksheet: Worksheet, styles: StyleRegistry): string {
  const grouped = new Map<string, ConditionalFormattingRule[]>();
  for (const rule of worksheet.conditionalFormatting) {
    const rules = grouped.get(rule.range) ?? [];
    rules.push(rule);
    grouped.set(rule.range, rules);
  }
  return [...grouped].map(([range, rules]) => {
    const serializedRules = [...rules].sort((a, b) => (a.priority ?? 0) - (b.priority ?? 0)).map(rule => {
      const dxfId = styles.registerDifferential(rule.style);
      const operator = rule.type === 'cellIs' ? ` operator="${rule.operator}"` : '';
      const priority = rule.priority ?? 1;
      const stopIfTrue = rule.stopIfTrue ? ' stopIfTrue="1"' : '';
      const formulae = typeof rule.formula === 'string' ? [rule.formula] : rule.formula;
      return `<cfRule type="${rule.type}" dxfId="${dxfId}" priority="${priority}"${operator}${stopIfTrue}>${formulae.map(formula => `<formula>${escapeXmlText(formula.startsWith('=') ? formula.slice(1) : formula)}</formula>`).join('')}</cfRule>`;
    }).join('');
    return `<conditionalFormatting sqref="${escapeXmlAttribute(range)}">${serializedRules}</conditionalFormatting>`;
  }).join('');
}

function serializeTable(table: Worksheet['tables'][number]): string {
  const columns = table.columns.map((column, index) => `<tableColumn id="${index + 1}" name="${escapeXmlAttribute(column.name)}"/>`).join('');
  const style = table.style ?? {};
  const styleName = style.name ?? 'TableStyleMedium2';
  const bool = (value: boolean | undefined) => value ? '1' : '0';
  return xmlDocument(`<table xmlns="${MAIN_NS}" id="${table.id}" name="${escapeXmlAttribute(table.name)}" displayName="${escapeXmlAttribute(table.name)}" ref="${escapeXmlAttribute(table.ref)}" totalsRowShown="0"><autoFilter ref="${escapeXmlAttribute(table.ref)}"/><tableColumns count="${table.columns.length}">${columns}</tableColumns><tableStyleInfo name="${escapeXmlAttribute(styleName)}" showFirstColumn="${bool(style.showFirstColumn)}" showLastColumn="${bool(style.showLastColumn)}" showRowStripes="${bool(style.showRowStripes)}" showColumnStripes="${bool(style.showColumnStripes)}"/></table>`);
}

function effectiveCellStyle(cellStyle: Cell['style'], rowStyle: Cell['style']): Cell['style'] {
  const style = { ...rowStyle, ...cellStyle };
  // Locked cells are the default in Excel. Avoid emitting an explicit cell style for
  // this default so row formatting can apply to cells created before the row was styled.
  if (style.protection?.locked === true && Object.keys(style).length === 1) delete style.protection;
  return style;
}

function serializeCell(cell: Cell, styleId: number, relationships: WorksheetRelationship[], hyperlinks: string[]): string {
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
    const { hyperlink, text, tooltip } = value;
    if (typeof text !== 'string' || typeof hyperlink !== 'string' || !hyperlink.replace(/^#/, '').trim() ||
        (tooltip !== undefined && typeof tooltip !== 'string')) {
      throw new ValidationError(`Invalid hyperlink in cell ${cell.address}.`);
    }
    let destination: string;
    if (hyperlink.startsWith('#')) {
      destination = `location="${escapeXmlAttribute(hyperlink.slice(1))}"`;
    } else {
      const id = `rId${relationships.length + 1}`;
      relationships.push({ id, target: hyperlink, type: `${REL_NS}/hyperlink`, targetMode: 'External' });
      destination = `r:id="${id}"`;
    }
    const tip = tooltip === undefined ? '' : ` tooltip="${escapeXmlAttribute(tooltip)}"`;
    hyperlinks.push(`<hyperlink ref="${cell.address}" ${destination}${tip}/>`);
    return inlineStringCell(cell, text, style);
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
  const gridLines = worksheet.showGridLines ? '' : ' showGridLines="0"';
  const zoom = worksheet.zoomScale === 100 ? '' : ` zoomScale="${worksheet.zoomScale}"`;
  const rows = worksheet.freezePanes?.rows ?? 0;
  const columns = worksheet.freezePanes?.columns ?? 0;
  if (!Number.isInteger(rows) || rows < 0 || rows > 1_048_575) {
    throw new ValidationError('Frozen row count must be an integer from 0 to 1048575.');
  }
  if (!Number.isInteger(columns) || columns < 0 || columns > 16_383) {
    throw new ValidationError('Frozen column count must be an integer from 0 to 16383.');
  }
  if (rows === 0 && columns === 0) return `<sheetViews><sheetView workbookViewId="0"${gridLines}${zoom}/></sheetViews>`;
  const paneName = rows > 0 && columns > 0 ? 'bottomRight' : rows > 0 ? 'bottomLeft' : 'topRight';
  const topLeft = cellAddress(rows + 1, columns + 1);
  const xSplit = columns > 0 ? ` xSplit="${columns}"` : '';
  const ySplit = rows > 0 ? ` ySplit="${rows}"` : '';
  return `<sheetViews><sheetView workbookViewId="0"${gridLines}${zoom}><pane${xSplit}${ySplit} topLeftCell="${topLeft}" activePane="${paneName}" state="frozen"/><selection pane="${paneName}" activeCell="${topLeft}" sqref="${topLeft}"/></sheetView></sheetViews>`;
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
