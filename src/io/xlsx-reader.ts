import { Uint8ArrayReader, ZipReader } from '@zip.js/zip.js';
import type { Entry } from '@zip.js/zip.js';
import { InvalidWorkbookError, ResourceLimitError, UnsupportedFeatureError } from '../errors.js';
import type { ArchiveLimits } from '../security/archive-policy.js';
import { assertInputSize, DEFAULT_ARCHIVE_LIMITS, validateArchiveEntryName } from '../security/archive-policy.js';
import { assertSafeXlsxEntries } from '../security/xlsx-archive-guard.js';
import type { CellStyle, CellValue, ConditionalFormattingOperator, DataValidation, DataValidationOperator, FormulaValue, FreezePanes, HyperlinkValue, ImageExtension, RichTextValue, WorksheetProtectionOptions } from '../types.js';
import { Workbook } from '../model/workbook.js';
import { columnNumberToLetters } from '../model/cell.js';
import { child, descendants, localNameOf, parseSafeXml, textContent, type XmlNode } from './safe-xml.js';

type FileEntry = Entry & { directory: false; getData: NonNullable<Entry['getData']> };

interface Relationship {
  id: string;
  target: string;
  type: string;
  targetMode?: string;
}

interface StyleTable {
  styles: CellStyle[];
  dateStyles: boolean[];
  differentialStyles: Array<Pick<CellStyle, 'font' | 'fill' | 'border'>>;
}

interface SheetLoadContext {
  limits: ArchiveLimits;
  sharedStrings: Array<string | RichTextValue>;
  styleTable: StyleTable;
  files: Map<string, FileEntry>;
  cellCount: number;
  workbookTableIds: Set<number>;
  imageBytes: number;
}

const BUILTIN_FORMATS = new Map<number, string>([
  [0, 'General'], [1, '0'], [2, '0.00'], [3, '#,##0'], [4, '#,##0.00'],
  [9, '0%'], [10, '0.00%'], [11, '0.00E+00'], [12, '# ?/?'], [13, '# ??/??'],
  [14, 'm/d/yy'], [15, 'd-mmm-yy'], [16, 'd-mmm'], [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'], [19, 'h:mm:ss AM/PM'], [20, 'h:mm'], [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'], [45, 'mm:ss'], [46, '[h]:mm:ss'], [47, 'mmss.0'], [49, '@'],
]);

/** Reads the supported subset of XLSX files while enforcing ZIP and XML resource limits. */
export class XlsxReader {
  async readBuffer(input: ArrayBuffer, limits: ArchiveLimits = DEFAULT_ARCHIVE_LIMITS): Promise<Workbook> {
    assertInputSize(input, limits);
    const reader = new ZipReader(new Uint8ArrayReader(new Uint8Array(input)), { useWebWorkers: false });
    try {
      const entries: Entry[] = [];
      for await (const entry of reader.getEntriesGenerator()) {
        if (entries.length >= limits.maxEntries) throw new ResourceLimitError(`Archive has more than ${limits.maxEntries} entries.`);
        entries.push(entry);
      }
      const files = entries.filter((entry): entry is FileEntry => !entry.directory && typeof entry.getData === 'function');
      assertSafeXlsxEntries(entries, limits);
      const fileMap = new Map(files.map(file => [file.filename, file]));

      const contentTypes = await readXml(fileMap, '[Content_Types].xml', limits.maxEntryUncompressedBytes);
      if (localNameOf(contentTypes.name) !== 'Types') throw new InvalidWorkbookError('The XLSX content-types part is invalid.');
      const workbookXml = await readXml(fileMap, 'xl/workbook.xml', limits.maxEntryUncompressedBytes);
      if (localNameOf(workbookXml.name) !== 'workbook') throw new InvalidWorkbookError('The workbook part is invalid.');
      const uses1904Dates = child(workbookXml, 'workbookPr')?.attributes.date1904;
      if (uses1904Dates === '1' || uses1904Dates === 'true') {
        throw new UnsupportedFeatureError('The 1904 date system is not supported yet.');
      }
      if (child(workbookXml, 'definedNames') || child(workbookXml, 'externalReferences')) {
        throw new UnsupportedFeatureError('Defined names and external workbook references are not supported yet.');
      }
      const workbookRelationshipsXml = await readXml(fileMap, 'xl/_rels/workbook.xml.rels', limits.maxEntryUncompressedBytes);
      const workbookRelationships = parseRelationships(workbookRelationshipsXml);
      const sheetElements = child(workbookXml, 'sheets')?.children.filter(node => localNameOf(node.name) === 'sheet') ?? [];
      if (sheetElements.length === 0) throw new InvalidWorkbookError('The workbook does not contain any worksheets.');
      if (sheetElements.length > limits.maxWorksheets) {
        throw new ResourceLimitError(`Workbook has ${sheetElements.length} worksheets; limit is ${limits.maxWorksheets}.`);
      }

      const sharedStringEntry = fileMap.get('xl/sharedStrings.xml');
      const sharedStrings = sharedStringEntry
        ? await readSharedStrings(sharedStringEntry, limits)
        : [];
      const stylesXml = fileMap.has('xl/styles.xml')
        ? await readXml(fileMap, 'xl/styles.xml', limits.maxEntryUncompressedBytes)
        : undefined;
      const styleTable = stylesXml ? parseStyleTable(stylesXml) : { styles: [{}], dateStyles: [false], differentialStyles: [] };
      const workbook = new Workbook();
      await readProperties(workbook, fileMap, limits.maxEntryUncompressedBytes);
      const context: SheetLoadContext = { limits, sharedStrings, styleTable, files: fileMap, cellCount: 0, workbookTableIds: new Set(), imageBytes: 0 };

      for (const sheetNode of sheetElements) {
        const name = sheetNode.attributes.name;
        const relationshipId = sheetNode.attributes['r:id'];
        if (!name || !relationshipId) throw new InvalidWorkbookError('A worksheet is missing its name or relationship ID.');
        const relationship = workbookRelationships.get(relationshipId);
        if (!relationship || relationship.targetMode === 'External' || !relationship.type.endsWith('/worksheet')) throw new InvalidWorkbookError(`Worksheet relationship is invalid: ${relationshipId}.`);
        const sheetPath = resolveRelationshipTarget('xl/workbook.xml', relationship.target);
        const sheetXml = await readXml(fileMap, sheetPath, limits.maxEntryUncompressedBytes);
        const worksheet = workbook.addWorksheet(name, { state: parseSheetState(sheetNode.attributes.state) });
        await loadWorksheet(sheetXml, sheetPath, worksheet, context);
      }
      const views = child(workbookXml, 'bookViews');
      const activeTab = views && child(views, 'workbookView')?.attributes.activeTab;
      if (activeTab !== undefined) {
        if (!/^\+?\d+$/.test(activeTab.trim())) throw new InvalidWorkbookError('Invalid activeTab in workbook XML.');
        const sheet = workbook.worksheets[parseIndex(activeTab, sheetElements.length, 'activeTab')];
        // A saved first-visible tab is indistinguishable from the automatic fallback.
        if (sheet?.state === 'visible' && sheet !== workbook.activeWorksheet) workbook.activeWorksheet = sheet;
      }
      return workbook;
    } catch (error) {
      if (error instanceof InvalidWorkbookError || error instanceof ResourceLimitError || error instanceof UnsupportedFeatureError) throw error;
      throw new InvalidWorkbookError('The XLSX archive is malformed or could not be read.', { cause: error });
    } finally {
      await reader.close();
    }
  }
}

async function readProperties(workbook: Workbook, files: Map<string, FileEntry>, maxBytes: number): Promise<void> {
  if (!files.has('_rels/.rels')) return;
  const relationships = parseRelationships(await readXml(files, '_rels/.rels', maxBytes));
  const seen = new Set<string>();
  for (const { type, target, targetMode } of relationships.values()) {
    const core = type.endsWith('/metadata/core-properties');
    if (!core && !type.endsWith('/extended-properties')) continue;
    const rootName = core ? 'coreProperties' : 'Properties';
    if (seen.has(rootName) || (targetMode && targetMode !== 'Internal')) {
      throw new InvalidWorkbookError(`Invalid ${rootName} relationship.`);
    }
    seen.add(rootName);
    const root = await readXml(files, resolveRelationshipTarget('', target), maxBytes);
    if (localNameOf(root.name) !== rootName) throw new InvalidWorkbookError(`Invalid ${rootName} part.`);
    function value(name: string): string | undefined {
      const nodes = root.children.filter(node => localNameOf(node.name) === name);
      if (nodes.length > 1 || nodes[0]?.children.length) throw new InvalidWorkbookError(`Invalid workbook property: ${name}.`);
      return nodes[0]?.text;
    }
    if (!core) {
      const company = value('Company');
      if (company !== undefined) workbook.properties.company = company;
      continue;
    }
    for (const key of ['creator', 'title', 'subject', 'description', 'lastModifiedBy', 'keywords', 'category'] as const) {
      const text = value(key);
      if (text !== undefined) workbook.properties[key] = text;
    }
    for (const key of ['created', 'modified'] as const) {
      const text = value(key)?.trim();
      if (text === undefined) continue;
      const date = new Date(text);
      // Date alone normalizes impossible calendar dates and accepts local times.
      if (!/^\d{4}-\d\d-\d\dT(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/.test(text) ||
          !Number.isFinite(date.getTime()) || date.getUTCFullYear() < 1 || date.getUTCFullYear() > 9999 ||
          new Date(text.slice(0, 10)).toISOString().slice(0, 10) !== text.slice(0, 10)) {
        throw new InvalidWorkbookError(`Invalid workbook date: ${key}.`);
      }
      workbook.properties[key] = date;
    }
  }
}

async function readSharedStrings(entry: FileEntry, limits: ArchiveLimits): Promise<Array<string | RichTextValue>> {
  if (entry.uncompressedSize > limits.maxSharedStringBytes) {
    throw new ResourceLimitError(`Shared strings exceed ${limits.maxSharedStringBytes} bytes.`);
  }
  const root = parseSafeXml(await readEntryText(entry, limits.maxSharedStringBytes), { maxNodes: limits.maxCells * 4 });
  if (localNameOf(root.name) !== 'sst') throw new InvalidWorkbookError('The shared-strings part is invalid.');
  return root.children.filter(node => localNameOf(node.name) === 'si').map(parseRichTextContainer);
}

function parseRelationships(root: XmlNode): Map<string, Relationship> {
  if (localNameOf(root.name) !== 'Relationships') throw new InvalidWorkbookError('An OOXML relationships part is invalid.');
  const relationships = new Map<string, Relationship>();
  for (const node of root.children.filter(item => localNameOf(item.name) === 'Relationship')) {
    const id = node.attributes.Id;
    const target = node.attributes.Target;
    const type = node.attributes.Type;
    if (!id || !target || !type || relationships.has(id)) throw new InvalidWorkbookError('An OOXML relationship has a missing or duplicate ID/target/type.');
    relationships.set(id, { id, target, type, ...(node.attributes.TargetMode ? { targetMode: node.attributes.TargetMode } : {}) });
  }
  return relationships;
}

async function loadWorksheet(root: XmlNode, sheetPath: string, worksheet: ReturnType<Workbook['addWorksheet']>, context: SheetLoadContext): Promise<void> {
  if (localNameOf(root.name) !== 'worksheet') throw new InvalidWorkbookError(`Worksheet XML is invalid: ${sheetPath}.`);
  const unsupported = new Set(['oleObjects', 'controls', 'pivotTableParts', 'extLst']);
  const unsupportedNode = root.children.find(node => unsupported.has(localNameOf(node.name)));
  if (unsupportedNode) throw new UnsupportedFeatureError(`Worksheet feature ${localNameOf(unsupportedNode.name)} is not supported yet.`);
  const sheetPr = child(root, 'sheetPr');
  const tabColor = sheetPr && child(sheetPr, 'tabColor');
  if (tabColor) {
    const { theme, indexed, tint } = tabColor.attributes;
    if ([theme, indexed].some(value => value !== undefined && !/^\d+$/.test(value)) || tint?.trim() === '') {
      throw new InvalidWorkbookError('Invalid worksheet tab color.');
    }
    worksheet.tabColor = {
      ...parseColor(tabColor),
      ...(boolAttribute(tabColor, 'auto') ? { auto: true } : {}),
      ...(tint !== undefined ? { tint: finiteNumber(tint, 'tab color tint') } : {}),
    };
  }
  const sheetFormat = child(root, 'sheetFormatPr');
  for (const attribute of ['defaultRowHeight', 'defaultColWidth'] as const) {
    const value = sheetFormat?.attributes[attribute];
    if (value === undefined) continue;
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value.trim())) {
      throw new InvalidWorkbookError(`Invalid ${attribute} in worksheet XML.`);
    }
    if (attribute === 'defaultRowHeight') worksheet.defaultRowHeight = finiteNumber(value, attribute);
    else worksheet.defaultColumnWidth = finiteNumber(value, attribute);
  }

  const columnNodes = child(root, 'cols')?.children.filter(node => localNameOf(node.name) === 'col') ?? [];
  let expandedColumns = 0;
  for (const col of columnNodes) {
    const min = parseIntegerAttribute(col, 'min', 1, 16_384);
    const max = parseIntegerAttribute(col, 'max', min, 16_384);
    expandedColumns += max - min + 1;
    if (expandedColumns > 16_384) throw new ResourceLimitError('Worksheet column definitions exceed the supported column budget.');
    const width = col.attributes.width === undefined ? undefined : finiteNumber(col.attributes.width, 'column width');
    const inherited = width !== undefined && width === worksheet.defaultColumnWidth && !boolAttribute(col, 'customWidth');
    for (let column = min; column <= max; column += 1) {
      const model = worksheet.getColumn(column);
      if (width !== undefined && !inherited) model.width = width;
      model.hidden = col.attributes.hidden === '1' || col.attributes.hidden === 'true';
      const styleIndex = col.attributes.style === undefined ? 0 : parseIndex(col.attributes.style, context.styleTable.styles.length, 'column style');
      applyStyle(model.style, context.styleTable.styles[styleIndex]!);
    }
  }

  const sheetRelationships = await readOptionalRelationships(context.files, relationshipPartPath(sheetPath), context.limits.maxEntryUncompressedBytes);
  const hyperlinkByCell = new Map<string, HyperlinkValue>();
  for (const hyperlink of child(root, 'hyperlinks')?.children ?? []) {
    if (localNameOf(hyperlink.name) !== 'hyperlink') continue;
    const { ref, location, display, tooltip, 'r:id': id } = hyperlink.attributes;
    if (!ref) throw new InvalidWorkbookError('Hyperlink is missing its cell reference.');
    const { row, column } = parseCellAddress(ref);
    const address = `${columnNumberToLetters(column)}${row}`;
    if (hyperlinkByCell.has(address)) throw new InvalidWorkbookError(`Duplicate hyperlink at ${address}.`);
    let target: string;
    if (id !== undefined) {
      const relationship = sheetRelationships.get(id);
      if (!relationship || !relationship.type.endsWith('/hyperlink') || relationship.targetMode !== 'External') {
        throw new InvalidWorkbookError(`Invalid hyperlink relationship: ${id}.`);
      }
      // Excel can store a URL fragment separately from the external address.
      target = relationship.target + (location ? `#${location}` : '');
    } else {
      if (!location?.trim()) throw new InvalidWorkbookError(`Hyperlink at ${ref} is missing its destination.`);
      target = `#${location}`;
    }
    hyperlinkByCell.set(address, { text: display ?? target, hyperlink: target, ...(tooltip !== undefined ? { tooltip } : {}) });
  }

  const sheetData = child(root, 'sheetData');
  let priorRow = 0;
  for (const rowNode of sheetData?.children.filter(node => localNameOf(node.name) === 'row') ?? []) {
    const rowNumber = rowNode.attributes.r === undefined ? priorRow + 1 : parseIntegerAttribute(rowNode, 'r', 1, context.limits.maxRows);
    if (rowNumber > context.limits.maxRows) throw new ResourceLimitError(`Worksheet row count exceeds ${context.limits.maxRows}.`);
    priorRow = rowNumber;
    const rowStyle = rowNode.attributes.s === undefined ? undefined : context.styleTable.styles[parseIndex(rowNode.attributes.s, context.styleTable.styles.length, 'row style')];
    if (rowStyle) applyStyle(worksheet.getRow(rowNumber).style, rowStyle);
    let priorColumn = 0;
    for (const cellNode of rowNode.children.filter(node => localNameOf(node.name) === 'c')) {
      context.cellCount += 1;
      if (context.cellCount > context.limits.maxCells) throw new ResourceLimitError(`Workbook has more than ${context.limits.maxCells} cells.`);
      const reference = cellNode.attributes.r;
      const { row, column } = reference ? parseCellAddress(reference) : { row: rowNumber, column: priorColumn + 1 };
      if (row !== rowNumber) throw new InvalidWorkbookError(`Cell ${reference} is stored in the wrong row.`);
      priorColumn = column;
      const styleIndex = cellNode.attributes.s === undefined ? 0 : parseIndex(cellNode.attributes.s, context.styleTable.styles.length, 'cell style');
      const style = context.styleTable.styles[styleIndex] ?? {};
      const cell = worksheet.getCell(row, column);
      if (cellNode.attributes.s !== undefined && styleIndex !== 0) applyStyle(cell.style, style);
      const value = parseCellValue(cellNode, context.sharedStrings, context.styleTable.dateStyles[styleIndex] ?? false);
      if (value !== undefined) cell.value = value;
      const hyperlink = hyperlinkByCell.get(cell.address);
      if (hyperlink) {
        if (cell.value !== null) hyperlink.text = cell.text;
        cell.value = hyperlink;
        hyperlinkByCell.delete(cell.address);
      }
    }
  }

  // Some producers store only the hyperlink's display attribute, without a cell record.
  for (const [address, hyperlink] of hyperlinkByCell) {
    const { row, column } = parseCellAddress(address);
    if (row > context.limits.maxRows || ++context.cellCount > context.limits.maxCells) {
      throw new ResourceLimitError('Hyperlink exceeds worksheet row or workbook cell limits.');
    }
    worksheet.getCell(row, column).value = hyperlink;
  }

  const view = child(child(root, 'sheetViews') ?? root, 'sheetView');
  if (view) {
    worksheet.showGridLines = boolAttribute(view, 'showGridLines') ?? true;
    if (view.attributes.zoomScale !== undefined) {
      if (!/^\+?\d+$/.test(view.attributes.zoomScale.trim())) throw new InvalidWorkbookError('Invalid zoomScale in worksheet XML.');
      worksheet.zoomScale = parseIntegerAttribute(view, 'zoomScale', 10, 400);
    }
  }
  const pane = view ? child(view, 'pane') : undefined;
  if (pane) worksheet.freezePanes = parseFreezePanes(pane);

  const autoFilter = child(root, 'autoFilter')?.attributes.ref;
  if (autoFilter) worksheet.autoFilter = parseAutoFilter(autoFilter);
  for (const mergeNode of child(root, 'mergeCells')?.children ?? []) {
    if (localNameOf(mergeNode.name) !== 'mergeCell') continue;
    const reference = mergeNode.attributes.ref;
    if (!reference) throw new InvalidWorkbookError('A merged cell is missing its range.');
    try {
      worksheet.mergeCells(reference.replace(/\$/g, ''));
    } catch (error) {
      throw new InvalidWorkbookError(`A merged cell range is invalid: ${reference}.`, { cause: error });
    }
  }
  for (const formattingNode of root.children.filter(node => localNameOf(node.name) === 'conditionalFormatting')) {
    parseConditionalFormatting(formattingNode, worksheet, context.styleTable);
  }
  const protectionNode = child(root, 'sheetProtection');
  if (protectionNode) worksheet.protection = parseWorksheetProtection(protectionNode);
  for (const validationNode of child(root, 'dataValidations')?.children ?? []) {
    if (localNameOf(validationNode.name) !== 'dataValidation') continue;
    const address = validationNode.attributes.sqref;
    if (!address) throw new InvalidWorkbookError('A data validation is missing its cell range.');
    const type = validationNode.attributes.type;
    if (type !== 'list' && type !== 'whole' && type !== 'decimal' && type !== 'date' && type !== 'textLength') continue;
    const formulae = validationNode.children.filter(node => /^formula[12]$/.test(localNameOf(node.name)))
      .sort((a, b) => Number(localNameOf(a.name).slice(-1)) - Number(localNameOf(b.name).slice(-1)))
      .map(textContent);
    if (formulae.length === 0 || formulae.length > 2) throw new InvalidWorkbookError(`Data validation at ${address} has invalid formulas.`);
    const operator = validationNode.attributes.operator;
    const operators: DataValidationOperator[] = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
    if (type !== 'list' && (!operator || !operators.includes(operator as DataValidationOperator))) {
      throw new InvalidWorkbookError(`Data validation at ${address} has an invalid operator.`);
    }
    if (type !== 'list') {
      const needsTwo = operator === 'between' || operator === 'notBetween';
      if (formulae.length !== (needsTwo ? 2 : 1)) throw new InvalidWorkbookError(`Data validation at ${address} has an invalid formula count.`);
    }
    const allowBlank = boolAttribute(validationNode, 'allowBlank');
    const showErrorMessage = boolAttribute(validationNode, 'showErrorMessage');
    const showInputMessage = boolAttribute(validationNode, 'showInputMessage');
    const errorStyle = validationNode.attributes.errorStyle;
    if (errorStyle && !['stop', 'warning', 'information'].includes(errorStyle)) {
      throw new InvalidWorkbookError(`Data validation at ${address} has an invalid errorStyle.`);
    }
    const common = {
      formulae: formulae as [string] | [string, string],
      ...(allowBlank !== undefined ? { allowBlank } : {}),
      ...(showInputMessage !== undefined ? { showInputMessage } : {}),
      ...(showErrorMessage !== undefined ? { showErrorMessage } : {}),
      ...(errorStyle ? { errorStyle: errorStyle as 'stop' | 'warning' | 'information' } : {}),
      ...(validationNode.attributes.errorTitle ? { errorTitle: validationNode.attributes.errorTitle } : {}),
      ...(validationNode.attributes.error ? { error: validationNode.attributes.error } : {}),
      ...(validationNode.attributes.promptTitle ? { promptTitle: validationNode.attributes.promptTitle } : {}),
      ...(validationNode.attributes.prompt ? { prompt: validationNode.attributes.prompt } : {}),
    };
    const validation: DataValidation = type === 'list'
      ? { type: 'list', ...common }
      : { type, operator: operator as DataValidationOperator, ...common };
    worksheet.dataValidations.push({ address, validation });
  }

  for (const tablePart of child(root, 'tableParts')?.children ?? []) {
    if (localNameOf(tablePart.name) !== 'tablePart') continue;
    const relationshipId = tablePart.attributes['r:id'];
    const relationship = relationshipId ? sheetRelationships.get(relationshipId) : undefined;
    if (!relationship || relationship.targetMode === 'External' || !relationship.type.endsWith('/table')) {
      throw new InvalidWorkbookError(`Worksheet table relationship is invalid: ${relationshipId ?? '(missing)'}.`);
    }
    const tablePath = resolveRelationshipTarget(sheetPath, relationship.target);
    const tableXml = await readXml(context.files, tablePath, context.limits.maxEntryUncompressedBytes);
    if (localNameOf(tableXml.name) !== 'table') throw new InvalidWorkbookError(`Table part is invalid: ${tablePath}.`);
    const id = parseIntegerAttribute(tableXml, 'id', 1, Number.MAX_SAFE_INTEGER);
    const name = tableXml.attributes.displayName ?? tableXml.attributes.name;
    const ref = tableXml.attributes.ref;
    const columnsNode = child(tableXml, 'tableColumns');
    if ((tableXml.attributes.headerRowCount !== undefined && tableXml.attributes.headerRowCount !== '1') || Number(tableXml.attributes.totalsRowCount ?? '0') > 0) {
      throw new UnsupportedFeatureError(`Table ${name ?? id} uses a non-standard header or totals row.`);
    }
    if (child(tableXml, 'sortState') || child(tableXml, 'extLst') || (child(tableXml, 'autoFilter')?.children.length ?? 0) > 0) {
      throw new UnsupportedFeatureError(`Table ${name ?? id} contains sorting, filter criteria, or extensions that are not supported.`);
    }
    const tableColumnNodes = columnsNode?.children.filter(node => localNameOf(node.name) === 'tableColumn') ?? [];
    if (tableColumnNodes.some(node => node.attributes.totalsRowFunction || node.attributes.totalsRowLabel || child(node, 'calculatedColumnFormula') || child(node, 'totalsRowFormula'))) {
      throw new UnsupportedFeatureError(`Table ${name ?? id} contains totals or calculated-column definitions that are not supported.`);
    }
    const columns = tableColumnNodes.map(node => node.attributes.name ?? '');
    if (!name || !ref || columns.length === 0) throw new InvalidWorkbookError(`Table part is missing required metadata: ${tablePath}.`);
    if (columnsNode?.attributes.count !== undefined && Number(columnsNode.attributes.count) !== columns.length) {
      throw new InvalidWorkbookError(`Table column count ${columnsNode.attributes.count} does not match ${columns.length} definitions: ${tablePath}.`);
    }
    const styleNode = child(tableXml, 'tableStyleInfo');
    const styleName = styleNode?.attributes.name;
    if (styleName && !/^TableStyle(?:Light(?:[1-9]|1\d|2[01])|Medium(?:[1-9]|1\d|2[0-8])|Dark(?:[1-9]|1[01]))$/.test(styleName)) {
      throw new UnsupportedFeatureError(`Custom table style is not supported: ${styleName}.`);
    }
    const style = styleNode ? {
      ...(styleName ? { name: styleName } : {}),
      ...(styleNode.attributes.showFirstColumn !== undefined ? { showFirstColumn: parseBoolean(styleNode.attributes.showFirstColumn, 'showFirstColumn') } : {}),
      ...(styleNode.attributes.showLastColumn !== undefined ? { showLastColumn: parseBoolean(styleNode.attributes.showLastColumn, 'showLastColumn') } : {}),
      ...(styleNode.attributes.showRowStripes !== undefined ? { showRowStripes: parseBoolean(styleNode.attributes.showRowStripes, 'showRowStripes') } : {}),
      ...(styleNode.attributes.showColumnStripes !== undefined ? { showColumnStripes: parseBoolean(styleNode.attributes.showColumnStripes, 'showColumnStripes') } : {}),
    } : undefined;
    let table: ReturnType<typeof worksheet.addTable>;
    try {
      table = worksheet.addTable({ name, ref, columns, ...(style ? { style } : {}) });
    } catch (error) {
      throw new InvalidWorkbookError(`Table definition is invalid: ${name}.`, { cause: error });
    }
    if (context.workbookTableIds.has(id)) throw new InvalidWorkbookError(`Duplicate table ID in workbook: ${id}.`);
    context.workbookTableIds.add(id);
    table.id = id;
  }
  const drawingNode = child(root, 'drawing');
  if (drawingNode) {
    const relationshipId = drawingNode.attributes['r:id'];
    const relationship = relationshipId ? sheetRelationships.get(relationshipId) : undefined;
    if (!relationship || relationship.targetMode === 'External' || !relationship.type.endsWith('/drawing')) {
      throw new InvalidWorkbookError(`Worksheet drawing relationship is invalid: ${relationshipId ?? '(missing)'}.`);
    }
    const drawingPath = resolveRelationshipTarget(sheetPath, relationship.target);
    const drawingXml = await readXml(context.files, drawingPath, context.limits.maxEntryUncompressedBytes);
    if (localNameOf(drawingXml.name) !== 'wsDr') throw new InvalidWorkbookError(`Drawing part is invalid: ${drawingPath}.`);
    const drawingRelationships = await readOptionalRelationships(context.files, relationshipPartPath(drawingPath), context.limits.maxEntryUncompressedBytes);
    for (const anchor of drawingXml.children) {
      if (localNameOf(anchor.name) !== 'twoCellAnchor') throw new UnsupportedFeatureError('Only two-cell anchored images are supported.');
      const picture = child(anchor, 'pic');
      if (!picture) throw new UnsupportedFeatureError('Drawings may contain images only; shapes and charts are not supported.');
      const from = child(anchor, 'from');
      const to = child(anchor, 'to');
      if (!from || !to) throw new InvalidWorkbookError('An image anchor is missing its start or end position.');
      const fromColumn = parseAnchorCoordinate(from, 'col', 0, 16_383);
      const fromRow = parseAnchorCoordinate(from, 'row', 0, 1_048_575);
      const toColumn = parseAnchorCoordinate(to, 'col', 0, 16_384);
      const toRow = parseAnchorCoordinate(to, 'row', 0, 1_048_576);
      if (toColumn < fromColumn || toRow < fromRow) throw new InvalidWorkbookError('An image anchor ends before it starts.');
      const range = `${columnNumberToLetters(fromColumn + 1)}${fromRow + 1}:${columnNumberToLetters(Math.max(toColumn, fromColumn + 1))}${Math.max(toRow, fromRow + 1)}`;
      const blipFill = child(picture, 'blipFill');
      const blip = blipFill ? child(blipFill, 'blip') : undefined;
      const imageRelationshipId = blip?.attributes['r:embed'];
      const imageRelationship = imageRelationshipId ? drawingRelationships.get(imageRelationshipId) : undefined;
      if (!imageRelationship || imageRelationship.targetMode === 'External' || !imageRelationship.type.endsWith('/image')) {
        throw new InvalidWorkbookError(`Drawing image relationship is invalid: ${imageRelationshipId ?? '(missing)'}.`);
      }
      const imagePath = resolveRelationshipTarget(drawingPath, imageRelationship.target);
      const extensionFromPath = /\.([^.\/]+)$/.exec(imagePath)?.[1]?.toLowerCase();
      const extension: ImageExtension = extensionFromPath === 'png' ? 'png' : extensionFromPath === 'jpeg' || extensionFromPath === 'jpg' ? 'jpeg' : (() => { throw new UnsupportedFeatureError(`Image format is not supported: ${extensionFromPath ?? '(unknown)'}.`); })();
      const imageEntry = context.files.get(imagePath);
      if (!imageEntry) throw new InvalidWorkbookError(`Drawing image is missing: ${imagePath}.`);
      if (imageEntry.uncompressedSize > 25 * 1024 * 1024) throw new ResourceLimitError(`Image exceeds the 25 MiB image limit: ${imagePath}.`);
      context.imageBytes += imageEntry.uncompressedSize;
      if (context.imageBytes > 50 * 1024 * 1024) throw new ResourceLimitError('Images in the workbook exceed the 50 MiB total image limit.');
      const data = await readEntryBytes(imageEntry, 25 * 1024 * 1024);
      try {
        worksheet.addImage({ data, extension, range });
      } catch (error) {
        throw new InvalidWorkbookError(`Image data or anchor is invalid: ${imagePath}.`, { cause: error });
      }
    }
  }
  const commentsRelationships = [...sheetRelationships.values()].filter(item => item.type.endsWith('/comments'));
  if (commentsRelationships.length > 1) throw new UnsupportedFeatureError('Multiple comments parts on one worksheet are not supported.');
  const legacyDrawing = child(root, 'legacyDrawing');
  if (legacyDrawing) {
    const legacyId = legacyDrawing.attributes['r:id'];
    const legacyRelationship = legacyId ? sheetRelationships.get(legacyId) : undefined;
    if (!legacyRelationship || legacyRelationship.targetMode === 'External' || !legacyRelationship.type.endsWith('/vmlDrawing')) {
      throw new UnsupportedFeatureError('Only VML legacy drawings used for traditional cell notes are supported.');
    }
    if (commentsRelationships.length === 0) throw new UnsupportedFeatureError('VML drawings without traditional cell notes are not supported.');
  }
  if (commentsRelationships.length === 1) {
    const commentsRelationship = commentsRelationships[0]!;
    if (commentsRelationship.targetMode === 'External') throw new InvalidWorkbookError('Comments relationships cannot be external.');
    const commentsPath = resolveRelationshipTarget(sheetPath, commentsRelationship.target);
    const commentsXml = await readXml(context.files, commentsPath, context.limits.maxEntryUncompressedBytes);
    if (localNameOf(commentsXml.name) !== 'comments') throw new InvalidWorkbookError(`Comments part is invalid: ${commentsPath}.`);
    const authors = child(commentsXml, 'authors')?.children.filter(item => localNameOf(item.name) === 'author').map(textContent) ?? [];
    const commentNodes = child(commentsXml, 'commentList')?.children.filter(item => localNameOf(item.name) === 'comment') ?? [];
    const seenCommentCells = new Set<string>();
    for (const comment of commentNodes) {
      const reference = comment.attributes.ref;
      if (!reference) throw new InvalidWorkbookError('A comment is missing its cell reference.');
      const { row, column } = parseCellAddress(reference);
      const canonicalReference = `${columnNumberToLetters(column)}${row}`;
      if (seenCommentCells.has(canonicalReference)) throw new InvalidWorkbookError(`Duplicate comment for cell ${canonicalReference}.`);
      seenCommentCells.add(canonicalReference);
      const authorId = parseIntegerAttribute(comment, 'authorId', 0, Math.max(0, authors.length - 1));
      if (authors.length === 0) throw new InvalidWorkbookError('A comment refers to a missing author.');
      const textNode = child(comment, 'text');
      if (!textNode) throw new InvalidWorkbookError(`Comment at ${reference} is missing its text.`);
      const text = descendants(textNode, 't').map(textContent).join('');
      try {
        worksheet.getCell(row, column).note = { text, author: authors[authorId]! };
      } catch (error) {
        throw new InvalidWorkbookError(`Comment at ${reference} is invalid.`, { cause: error });
      }
    }
  }
}

function parseConditionalFormatting(node: XmlNode, worksheet: ReturnType<Workbook['addWorksheet']>, styleTable: StyleTable): void {
  const range = node.attributes.sqref;
  if (!range) throw new InvalidWorkbookError('A conditional formatting block is missing its range.');
  if (node.children.some(childNode => localNameOf(childNode.name) !== 'cfRule')) {
    throw new UnsupportedFeatureError('Conditional formatting extensions are not supported.');
  }
  for (const ruleNode of node.children) {
    const type = ruleNode.attributes.type;
    if (type !== 'cellIs' && type !== 'expression') {
      throw new UnsupportedFeatureError(`Conditional formatting rule type is not supported: ${type ?? '(missing)'}.`);
    }
    const allowedAttributes = new Set(['type', 'dxfId', 'priority', 'operator', 'stopIfTrue']);
    if (Object.keys(ruleNode.attributes).some(attribute => !allowedAttributes.has(attribute))) {
      throw new UnsupportedFeatureError(`Conditional formatting rule ${type} uses unsupported options.`);
    }
    if (ruleNode.children.some(item => localNameOf(item.name) !== 'formula')) {
      throw new UnsupportedFeatureError(`Conditional formatting rule ${type} contains unsupported child elements.`);
    }
    const dxfId = ruleNode.attributes.dxfId;
    if (dxfId === undefined) throw new InvalidWorkbookError('A conditional formatting rule is missing its differential style reference.');
    const dxfIndex = parseIndex(dxfId, styleTable.differentialStyles.length, 'conditional formatting differential style');
    const priority = parseIntegerAttribute(ruleNode, 'priority', 1, Number.MAX_SAFE_INTEGER);
    const formula = ruleNode.children.filter(item => localNameOf(item.name) === 'formula').map(textContent);
    const operator = ruleNode.attributes.operator as ConditionalFormattingOperator | undefined;
    const style = styleTable.differentialStyles[dxfIndex]!;
    const stopIfTrue = boolAttribute(ruleNode, 'stopIfTrue');
    try {
      worksheet.addConditionalFormatting({
        range,
        type,
        formula,
        ...(operator ? { operator } : {}),
        style,
        priority,
        ...(stopIfTrue !== undefined ? { stopIfTrue } : {}),
      });
    } catch (error) {
      throw new InvalidWorkbookError(`Conditional formatting rule at ${range} is invalid.`, { cause: error });
    }
  }
}

function parseCellValue(cell: XmlNode, sharedStrings: Array<string | RichTextValue>, isDate: boolean): CellValue | undefined {
  const type = cell.attributes.t;
  const formula = child(cell, 'f');
  const valueNode = child(cell, 'v');
  let value: CellValue | undefined;
  if (type === 'inlineStr') {
    const inline = child(cell, 'is');
    value = inline ? parseRichTextContainer(inline) : '';
  } else if (type === 's') {
    const index = valueNode ? Number(textContent(valueNode)) : NaN;
    if (!Number.isInteger(index) || index < 0 || index >= sharedStrings.length) throw new InvalidWorkbookError('A cell refers to a missing shared string.');
    value = sharedStrings[index]!;
  } else if (type === 'b') {
    const raw = valueNode ? textContent(valueNode) : '0';
    if (raw !== '0' && raw !== '1') throw new InvalidWorkbookError('A boolean cell has an invalid value.');
    value = raw === '1';
  } else if (type === 'e') {
    value = { error: valueNode ? textContent(valueNode) : '#VALUE!' };
  } else if (type === 'd') {
    const dateText = valueNode ? textContent(valueNode) : '';
    const date = new Date(dateText);
    if (!dateText || !Number.isFinite(date.getTime())) throw new InvalidWorkbookError('A date cell contains an invalid value.');
    value = date;
  } else if (type === 'str') {
    value = valueNode ? textContent(valueNode) : '';
  } else if (valueNode) {
    const number = Number(textContent(valueNode));
    if (!Number.isFinite(number)) throw new InvalidWorkbookError('A numeric cell has an invalid value.');
    value = isDate ? excelSerialToDate(number) : number;
  }

  if (!formula) return value;
  const formulaType = formula.attributes.t;
  if (formulaType === 'shared' || formulaType === 'array') {
    throw new UnsupportedFeatureError('Shared and array formulas cannot be loaded yet.');
  }
  let result: FormulaValue['result'];
  if (value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' || value instanceof Date) result = value;
  else result = undefined;
  return { formula: textContent(formula), ...(result !== undefined ? { result } : {}) };
}

function parseStyleTable(root: XmlNode): StyleTable {
  const customFormats = new Map<number, string>();
  for (const node of descendants(child(root, 'numFmts') ?? root, 'numFmt')) {
    const id = Number(node.attributes.numFmtId);
    if (Number.isInteger(id) && node.attributes.formatCode) customFormats.set(id, node.attributes.formatCode);
  }
  const fonts = (child(root, 'fonts')?.children ?? []).filter(node => localNameOf(node.name) === 'font').map(parseFont);
  const fills = (child(root, 'fills')?.children ?? []).filter(node => localNameOf(node.name) === 'fill').map(parseFill);
  const borders = (child(root, 'borders')?.children ?? []).filter(node => localNameOf(node.name) === 'border').map(parseBorder);
  if (borders.length === 0) borders.push({});
  const xfs = (child(root, 'cellXfs')?.children ?? []).filter(node => localNameOf(node.name) === 'xf');
  const differentialStyles = (child(root, 'dxfs')?.children ?? []).filter(node => localNameOf(node.name) === 'dxf').map(node => {
    if (node.children.some(item => !['font', 'fill', 'border'].includes(localNameOf(item.name)))) {
      throw new UnsupportedFeatureError('Conditional formatting differential styles may use only font, fill, and border.');
    }
    const differential: Pick<CellStyle, 'font' | 'fill' | 'border'> = {};
    const font = child(node, 'font');
    if (font) {
      const supportedFontItems = new Set(['b', 'i', 'u', 'sz', 'name', 'rFont', 'color']);
      if (font.children.some(item => !supportedFontItems.has(localNameOf(item.name)))) {
        throw new UnsupportedFeatureError('Conditional formatting font properties include unsupported settings.');
      }
      differential.font = parseFont(font);
    }
    const fill = child(node, 'fill');
    if (fill) {
      const parsedFill = parseFill(fill);
      if (!parsedFill) throw new UnsupportedFeatureError('Conditional formatting gradient fills are not supported.');
      differential.fill = parsedFill;
    }
    const border = child(node, 'border');
    if (border) {
      if (border.children.some(item => !['left', 'right', 'top', 'bottom'].includes(localNameOf(item.name)))) {
        throw new UnsupportedFeatureError('Conditional formatting diagonal borders are not supported.');
      }
      differential.border = parseBorder(border);
    }
    return differential;
  });
  const styles: CellStyle[] = [];
  const dateStyles: boolean[] = [];
  for (const xf of xfs) {
    const style: CellStyle = {};
    const font = fonts[Number(xf.attributes.fontId ?? 0)];
    const fill = fills[Number(xf.attributes.fillId ?? 0)];
    const border = borders[parseIndex(xf.attributes.borderId ?? '0', borders.length, 'border')];
    if (font && Object.keys(font).length > 0) style.font = font;
    if (fill) style.fill = fill;
    if (border && Object.keys(border).length > 0) style.border = border;
    const numFmtId = Number(xf.attributes.numFmtId ?? 0);
    const numFmt = customFormats.get(numFmtId) ?? BUILTIN_FORMATS.get(numFmtId);
    if (numFmt && numFmt !== 'General') style.numFmt = numFmt;
    const alignmentNode = child(xf, 'alignment');
    if (alignmentNode) style.alignment = parseAlignment(alignmentNode);
    const protectionNode = child(xf, 'protection');
    if (protectionNode) style.protection = {
      locked: protectionNode.attributes.locked !== '0',
      hidden: protectionNode.attributes.hidden === '1',
    };
    styles.push(style);
    dateStyles.push(numFmt ? isDateNumberFormat(numFmt) : false);
  }
  if (styles.length === 0) return { styles: [{}], dateStyles: [false], differentialStyles };
  return { styles, dateStyles, differentialStyles };
}

function parseFont(node: XmlNode): NonNullable<CellStyle['font']> {
  const result: NonNullable<CellStyle['font']> = {};
  if (child(node, 'b')) result.bold = true;
  if (child(node, 'i')) result.italic = true;
  const underline = child(node, 'u');
  if (underline) result.underline = underline.attributes.val === 'double' ? 'double' : 'single';
  const size = child(node, 'sz')?.attributes.val;
  if (size) result.size = finiteNumber(size, 'font size');
  const name = child(node, 'name')?.attributes.val ?? child(node, 'rFont')?.attributes.val;
  if (name) result.name = name;
  const color = child(node, 'color');
  if (color) result.color = parseColor(color);
  return result;
}

function parseFill(node: XmlNode): NonNullable<CellStyle['fill']> | undefined {
  const pattern = child(node, 'patternFill');
  if (!pattern) return undefined;
  const type = pattern.attributes.patternType ?? 'none';
  const fg = child(pattern, 'fgColor');
  const bg = child(pattern, 'bgColor');
  return {
    type: 'pattern',
    pattern: type,
    ...(fg ? { fgColor: parseColor(fg) } : {}),
    ...(bg ? { bgColor: parseColor(bg) } : {}),
  };
}

function parseBorder(node: XmlNode): NonNullable<CellStyle['border']> {
  const border: NonNullable<CellStyle['border']> = {};
  for (const sideName of ['left', 'right', 'top', 'bottom'] as const) {
    const sideNode = child(node, sideName);
    if (!sideNode) continue;
    const style = sideNode.attributes.style;
    const colorNode = child(sideNode, 'color');
    if (style || colorNode) {
      border[sideName] = {
        ...(style ? { style: style as NonNullable<NonNullable<CellStyle['border']>[typeof sideName]>['style'] & {} } : {}),
        ...(colorNode ? { color: parseColor(colorNode) } : {}),
      };
    }
  }
  return border;
}

function parseColor(node: XmlNode): { argb?: string; theme?: number; indexed?: number } {
  const result: { argb?: string; theme?: number; indexed?: number } = {};
  if (node.attributes.rgb) result.argb = node.attributes.rgb;
  if (node.attributes.theme !== undefined) result.theme = parseIntegerAttribute(node, 'theme', 0, 100_000);
  if (node.attributes.indexed !== undefined) result.indexed = parseIntegerAttribute(node, 'indexed', 0, 100_000);
  return result;
}

function parseAlignment(node: XmlNode): NonNullable<CellStyle['alignment']> {
  const result: NonNullable<CellStyle['alignment']> = {};
  const horizontal = node.attributes.horizontal;
  if (horizontal) result.horizontal = horizontal as NonNullable<NonNullable<CellStyle['alignment']>['horizontal']>;
  const vertical = node.attributes.vertical;
  if (vertical) result.vertical = vertical === 'center' ? 'middle' : vertical as NonNullable<NonNullable<CellStyle['alignment']>['vertical']>;
  if (node.attributes.wrapText !== undefined) result.wrapText = node.attributes.wrapText === '1' || node.attributes.wrapText === 'true';
  if (node.attributes.textRotation !== undefined) {
    const rotation = parseIntegerAttribute(node, 'textRotation', 0, 180);
    result.textRotation = rotation > 90 ? 90 - rotation : rotation;
  }
  if (node.attributes.indent !== undefined) {
    if (!/^\+?\d+$/.test(node.attributes.indent.trim())) throw new InvalidWorkbookError('Invalid alignment indent in styles XML.');
    result.indent = parseIntegerAttribute(node, 'indent', 0, 250);
  }
  return result;
}

function parseWorksheetProtection(node: XmlNode): WorksheetProtectionOptions {
  const result: WorksheetProtectionOptions = {};
  const hashAttributes = ['algorithmName', 'hashValue', 'saltValue', 'spinCount'] as const;
  const hasAnyHash = hashAttributes.some(attribute => node.attributes[attribute] !== undefined);
  if (hasAnyHash && hashAttributes.some(attribute => node.attributes[attribute] === undefined)) {
    throw new InvalidWorkbookError('Worksheet protection hash metadata is incomplete.');
  }
  if (node.attributes.algorithmName) result.algorithmName = node.attributes.algorithmName;
  if (node.attributes.hashValue) result.hashValue = node.attributes.hashValue;
  if (node.attributes.saltValue) result.saltValue = node.attributes.saltValue;
  if (node.attributes.spinCount !== undefined) result.spinCount = parseIntegerAttribute(node, 'spinCount', 0, Number.MAX_SAFE_INTEGER);
  if (node.attributes.selectLockedCells === '1') result.selectLockedCells = false;
  if (node.attributes.selectUnlockedCells === '1') result.selectUnlockedCells = false;
  for (const flag of ['formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'deleteColumns', 'deleteRows', 'sort', 'autoFilter', 'pivotTables'] as const) {
    if (node.attributes[flag] === '0') result[flag] = true;
  }
  return result;
}

function parseSheetState(state: string | undefined): 'visible' | 'hidden' | 'veryHidden' {
  if (state === 'hidden' || state === 'veryHidden') return state;
  if (state !== undefined && state !== 'visible') throw new InvalidWorkbookError(`Unsupported worksheet state: ${state}.`);
  return 'visible';
}

function parseAutoFilter(reference: string): NonNullable<ReturnType<Workbook['addWorksheet']>['autoFilter']> {
  const parts = reference.split(':');
  if (parts.length !== 2) throw new InvalidWorkbookError('AutoFilter range is invalid.');
  return { from: parseCellAddress(parts[0]!), to: parseCellAddress(parts[1]!) };
}

function parseFreezePanes(node: XmlNode): FreezePanes {
  if (node.attributes.state !== 'frozen') throw new UnsupportedFeatureError('Non-frozen worksheet pane splits are not supported yet.');
  const columns = node.attributes.xSplit === undefined ? 0 : parseIntegerAttribute(node, 'xSplit', 0, 16_383);
  const rows = node.attributes.ySplit === undefined ? 0 : parseIntegerAttribute(node, 'ySplit', 0, 1_048_575);
  if (rows === 0 && columns === 0) throw new InvalidWorkbookError('A frozen pane must freeze at least one row or column.');
  if (node.attributes.topLeftCell) {
    const topLeft = parseCellAddress(node.attributes.topLeftCell);
    if (topLeft.row !== rows + 1 || topLeft.column !== columns + 1) {
      throw new InvalidWorkbookError('Frozen pane split counts do not match topLeftCell.');
    }
  }
  return { ...(rows ? { rows } : {}), ...(columns ? { columns } : {}) };
}

function parseCellAddress(address: string): { row: number; column: number } {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(address);
  if (!match) throw new InvalidWorkbookError(`Invalid cell address in worksheet XML: ${address}.`);
  const column = [...match[1]!.toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(match[2]);
  if (column < 1 || column > 16_384 || row < 1 || row > 1_048_576) throw new InvalidWorkbookError(`Cell address is outside Excel limits: ${address}.`);
  return { row, column };
}

function parseIntegerAttribute(node: XmlNode, attribute: string, min: number, max: number): number {
  const value = Number(node.attributes[attribute]);
  if (!Number.isInteger(value) || value < min || value > max) throw new InvalidWorkbookError(`Invalid ${attribute} value in workbook XML.`);
  return value;
}

function parseIndex(value: string, length: number, label: string): number {
  const index = Number(value);
  if (!Number.isInteger(index) || index < 0 || index >= length) throw new InvalidWorkbookError(`Invalid ${label} index.`);
  return index;
}

function finiteNumber(value: string, label: string): number {
  const number = Number(value);
  if (!Number.isFinite(number)) throw new InvalidWorkbookError(`Invalid ${label} value in workbook XML.`);
  return number;
}

function boolAttribute(node: XmlNode, name: string): boolean | undefined {
  const value = node.attributes[name];
  if (value === undefined) return undefined;
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  throw new InvalidWorkbookError(`Invalid boolean ${name} in worksheet XML.`);
}

function parseBoolean(value: string, label: string): boolean {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  throw new InvalidWorkbookError(`Table attribute ${label} has an invalid boolean value.`);
}

function excelSerialToDate(serial: number): Date {
  const date = new Date(Date.UTC(1899, 11, 30) + serial * 86_400_000);
  if (!Number.isFinite(date.getTime())) throw new InvalidWorkbookError('A date cell contains an unsupported serial value.');
  return date;
}

function isDateNumberFormat(format: string): boolean {
  const normalized = format.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
  return /(?:y+|d+|h+|s+|m{1,4})/i.test(normalized);
}

function applyStyle(target: CellStyle, style: CellStyle): void {
  if (style.font) target.font = { ...style.font };
  if (style.fill) target.fill = { ...style.fill };
  if (style.numFmt) target.numFmt = style.numFmt;
  if (style.alignment) target.alignment = { ...style.alignment };
  if (style.border) target.border = structuredClone(style.border);
  if (style.protection) target.protection = { ...style.protection };
}

async function readOptionalRelationships(files: Map<string, FileEntry>, path: string, maxBytes: number): Promise<Map<string, Relationship>> {
  const file = files.get(path);
  if (!file) return new Map();
  return parseRelationships(parseSafeXml(await readEntryText(file, maxBytes)));
}

function parseRichTextContainer(node: XmlNode): string | RichTextValue {
  const runs = node.children.filter(item => localNameOf(item.name) === 'r');
  if (runs.length === 0) return descendants(node, 't').map(textContent).join('');
  return {
    richText: runs.map(run => {
      const text = child(run, 't');
      const properties = child(run, 'rPr');
      const font = properties ? parseFont(properties) : undefined;
      return { text: text ? textContent(text) : '', ...(font && Object.keys(font).length ? { font } : {}) };
    }),
  };
}

async function readXml(files: Map<string, FileEntry>, path: string, maxBytes: number): Promise<XmlNode> {
  const file = files.get(path);
  if (!file) throw new InvalidWorkbookError(`Required XLSX part is missing: ${path}.`);
  return parseSafeXml(await readEntryText(file, maxBytes));
}

async function readEntryText(entry: FileEntry, maxBytes: number): Promise<string> {
  if (entry.uncompressedSize > maxBytes) throw new ResourceLimitError(`XLSX part exceeds its read limit: ${entry.filename}.`);
  const chunks: Uint8Array[] = [];
  let totalBytes = 0;
  const output = new WritableStream<Uint8Array>({
    write(chunk) {
      totalBytes += chunk.byteLength;
      if (totalBytes > maxBytes) throw new ResourceLimitError(`XLSX part exceeds its read limit: ${entry.filename}.`);
      chunks.push(chunk.slice());
    },
  });
  await entry.getData(output, { useWebWorkers: false, checkSignature: true });
  const bytes = new Uint8Array(totalBytes);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch (error) {
    throw new InvalidWorkbookError(`XLSX part is not valid UTF-8: ${entry.filename}.`, { cause: error });
  }
}

async function readEntryBytes(entry: FileEntry, maxBytes: number): Promise<Uint8Array> {
  if (entry.uncompressedSize > maxBytes) throw new ResourceLimitError(`XLSX part exceeds its read limit: ${entry.filename}.`);
  const chunks: Uint8Array[] = [];
  let totalBytes = 0;
  const output = new WritableStream<Uint8Array>({
    write(chunk) {
      totalBytes += chunk.byteLength;
      if (totalBytes > maxBytes) throw new ResourceLimitError(`XLSX part exceeds its read limit: ${entry.filename}.`);
      chunks.push(chunk.slice());
    },
  });
  await entry.getData(output, { useWebWorkers: false, checkSignature: true });
  const bytes = new Uint8Array(totalBytes);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return bytes;
}

function parseAnchorCoordinate(parent: XmlNode, elementName: string, min: number, max: number): number {
  const coordinate = child(parent, elementName);
  if (!coordinate) throw new InvalidWorkbookError(`An image anchor is missing its ${elementName} coordinate.`);
  const value = Number(textContent(coordinate));
  if (!Number.isInteger(value) || value < min || value > max) throw new InvalidWorkbookError(`An image anchor has an invalid ${elementName} coordinate.`);
  return value;
}

function relationshipPartPath(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  const directory = slash < 0 ? '' : partPath.slice(0, slash + 1);
  const fileName = partPath.slice(slash + 1);
  return `${directory}_rels/${fileName}.rels`;
}

function resolveRelationshipTarget(ownerPath: string, target: string): string {
  if (!target || target.includes('\\') || target.includes('\u0000') || /^[A-Za-z][A-Za-z0-9+.-]*:/.test(target)) {
    throw new InvalidWorkbookError(`Unsafe internal relationship target: ${target}.`);
  }
  const parts = target.startsWith('/') ? [] : ownerPath.split('/').slice(0, -1);
  const targetParts = (target.startsWith('/') ? target.slice(1) : target).split('/');
  for (const part of targetParts) {
    if (part === '' || part === '.') continue;
    if (part === '..') {
      if (parts.length === 0) throw new InvalidWorkbookError(`Relationship escapes the XLSX package: ${target}.`);
      parts.pop();
    } else {
      parts.push(part);
    }
  }
  const resolved = parts.join('/');
  validateArchiveEntryName(resolved);
  return resolved;
}
