import { ResourceLimitError, ValidationError } from '../errors.js';
import type { AutoFilterRange, CellStyle, CellValue, ColumnDefinition, ConditionalFormattingOperator, ConditionalFormattingRule, DataValidation, FreezePanes, WorksheetImage, WorksheetImageOptions, WorksheetOptions, WorksheetTabColor, WorksheetProtectionOptions, WorksheetTable, WorksheetTableOptions } from '../types.js';
import { assertValidCellCoordinate, Cell, columnNumberToLetters } from './cell.js';
import { Column } from './column.js';
import { Row } from './row.js';
import type { Workbook } from './workbook.js';

export const DEFAULT_ROW_HEIGHT = 15;

export class Worksheet {
  private readonly rows = new Map<number, Map<number, Cell>>();
  private readonly rowStyles = new Map<number, CellStyle>();
  private readonly _columns = new Map<number, Column>();
  private readonly columnKeys = new Map<string, number>();
  private _name: string;
  private _state: 'visible' | 'hidden' | 'veryHidden' = 'visible';
  private _zoomScale = 100;
  private _showGridLines = true;
  private _tabColor: WorksheetTabColor | null = null;
  autoFilter: AutoFilterRange | null = null;
  /** Cell ranges merged on this worksheet, such as `A1:C1`. */
  mergedCells: string[] = [];
  readonly tables: WorksheetTable[] = [];
  readonly conditionalFormatting: ConditionalFormattingRule[] = [];
  readonly images: WorksheetImage[] = [];
  protection: WorksheetProtectionOptions | null = null;
  dataValidations: Array<{ address: string; validation: DataValidation }> = [];
  freezePanes: FreezePanes | null = null;
  private _defaultRowHeight = DEFAULT_ROW_HEIGHT;
  private _defaultColumnWidth: number | undefined;

  constructor(
    readonly workbook: Workbook,
    readonly id: number,
    name: string,
    options: WorksheetOptions = {}
  ) {
    this._name = name;
    if (options.state !== undefined) this.state = options.state;
    if (options.zoomScale !== undefined) this.zoomScale = options.zoomScale;
    if (options.showGridLines !== undefined) this.showGridLines = options.showGridLines;
    if (options.tabColor !== undefined) this.tabColor = options.tabColor;
    this.defaultColumnWidth = options.defaultColumnWidth;
    if (options.defaultRowHeight !== undefined) this.defaultRowHeight = options.defaultRowHeight;
  }

  get name(): string {
    return this._name;
  }

  set name(value: string) {
    this.workbook.assertAvailableWorksheetName(value, this);
    this._name = value;
  }

  get state(): 'visible' | 'hidden' | 'veryHidden' {
    return this._state;
  }

  set state(value: 'visible' | 'hidden' | 'veryHidden') {
    if (value !== 'visible' && value !== 'hidden' && value !== 'veryHidden') {
      throw new ValidationError('Worksheet state must be visible, hidden, or veryHidden.');
    }
    this._state = value;
  }

  get defaultColumnWidth(): number | undefined {
    return this._defaultColumnWidth;
  }

  set defaultColumnWidth(value: number | undefined) {
    // Excel's 255-character maximum can include fractional padding in defaultColWidth.
    if (value !== undefined && (!Number.isFinite(value) || value <= 0 || value >= 256)) {
      throw new ValidationError('defaultColumnWidth must be greater than 0 and less than 256.');
    }
    this._defaultColumnWidth = value;
  }

  get defaultRowHeight(): number {
    return this._defaultRowHeight;
  }

  set defaultRowHeight(value: number) {
    if (!Number.isFinite(value) || value < 0 || value > 409.5) {
      throw new ValidationError('defaultRowHeight must be a number from 0 to 409.5 points.');
    }
    this._defaultRowHeight = value;
  }

  get zoomScale(): number {
    return this._zoomScale;
  }

  set zoomScale(value: number) {
    if (!Number.isInteger(value) || value < 10 || value > 400) {
      throw new ValidationError('zoomScale must be an integer from 10 to 400.');
    }
    this._zoomScale = value;
  }

  get showGridLines(): boolean {
    return this._showGridLines;
  }

  set showGridLines(value: boolean) {
    if (typeof value !== 'boolean') throw new ValidationError('showGridLines must be a boolean.');
    this._showGridLines = value;
  }

  get tabColor(): Readonly<WorksheetTabColor> | null {
    return this._tabColor;
  }

  set tabColor(value: WorksheetTabColor | null) {
    if (value === null) {
      this._tabColor = null;
      return;
    }
    if (typeof value !== 'object' || Array.isArray(value)) throw new ValidationError('Invalid worksheet tab color.');
    const color = { ...value };
    const { argb, theme, indexed, auto, tint } = color;
    if ([argb, theme, indexed, auto].filter(source => source !== undefined).length !== 1 ||
        (argb !== undefined && (typeof argb !== 'string' || !/^[0-9a-f]{8}$/i.test(argb))) ||
        (theme !== undefined && (!Number.isInteger(theme) || theme < 0 || theme > 11)) ||
        (indexed !== undefined && (!Number.isInteger(indexed) || indexed < 0 || indexed > 65)) ||
        (auto !== undefined && auto !== true) ||
        (tint !== undefined && (!Number.isFinite(tint) || tint < -1 || tint > 1))) {
      throw new ValidationError('Invalid worksheet tab color. Specify one color source and an optional tint from -1 to 1.');
    }
    this._tabColor = Object.freeze(color);
  }

  get columnCount(): number {
    let max = 0;
    for (const columnNumber of this._columns.keys()) max = Math.max(max, columnNumber);
    for (const row of this.rows.values()) {
      for (const column of row.keys()) max = Math.max(max, column);
    }
    return max;
  }

  get rowCount(): number {
    let max = 0;
    for (const rowNumber of this.rowStyles.keys()) max = Math.max(max, rowNumber);
    for (const [rowNumber, cells] of this.rows) {
      if (cells.size > 0) max = Math.max(max, rowNumber);
    }
    return max;
  }

  getCell(row: number, column: number): Cell {
    assertValidCellCoordinate(row, column);
    let rowCells = this.rows.get(row);
    if (!rowCells) {
      rowCells = new Map<number, Cell>();
      this.rows.set(row, rowCells);
    }

    let cell = rowCells.get(column);
    if (!cell) {
      const address = `${columnNumberToLetters(column)}${row}`;
      cell = new Cell(row, column, address);
      const rowStyle = this.rowStyles.get(row);
      const columnStyle = this._columns.get(column)?.style;
      Object.assign(cell.style, columnStyle, rowStyle);
      rowCells.set(column, cell);
    }
    return cell;
  }

  getRow(rowNumber: number): Row {
    if (!Number.isInteger(rowNumber) || rowNumber < 1 || rowNumber > 1_048_576) {
      throw new ValidationError(`Row must be an integer from 1 to 1048576; received ${rowNumber}.`);
    }
    let rowCells = this.rows.get(rowNumber);
    if (!rowCells) {
      rowCells = new Map<number, Cell>();
      this.rows.set(rowNumber, rowCells);
    }
    let style = this.rowStyles.get(rowNumber);
    if (!style) {
      style = {};
      this.rowStyles.set(rowNumber, style);
    }
    return new Row(this, rowNumber, rowCells, style);
  }

  addRow(values: readonly unknown[] | Record<string, unknown>): Row {
    const rowNumber = this.rowCount + 1;
    const row = this.getRow(rowNumber);
    const columnDefinitions = this.columnsList;

    if (Array.isArray(values)) {
      values.forEach((value, index) => {
        const column = index + 1;
        if (value === undefined) return;
        const cell = row.getCell(column);
        const definition = columnDefinitions[column - 1];
        if (definition) Object.assign(cell.style, definition.style);
        cell.value = value as never;
      });
    } else {
      const rowObject = values as Record<string, unknown>;
      columnDefinitions.forEach((definition, index) => {
        if (!definition.key || !Object.hasOwn(rowObject, definition.key)) return;
        const value = rowObject[definition.key];
        if (value === undefined) return;
        const cell = row.getCell(index + 1);
        Object.assign(cell.style, definition.style);
        cell.value = value as never;
      });
    }
    return row;
  }

  protect(password = '', options: WorksheetProtectionOptions = {}): Promise<void> {
    this.protection = { ...options, ...(password ? { password } : {}) };
    return Promise.resolve();
  }

  unprotect(): void {
    this.protection = null;
  }

  mergeCells(range: string): void {
    const normalized = normalizeCellRange(range);
    const target = rangeCoordinates(normalized);
    for (const existing of this.mergedCells) {
      const current = rangeCoordinates(existing);
      if (target.fromRow <= current.toRow && target.toRow >= current.fromRow &&
          target.fromColumn <= current.toColumn && target.toColumn >= current.fromColumn) {
        throw new ValidationError(`Merged cell range overlaps an existing merge: ${existing}.`);
      }
    }
    for (const [row, cells] of this.rows) {
      if (row < target.fromRow || row > target.toRow) continue;
      for (const [column, cell] of cells) {
        const isTopLeft = row === target.fromRow && column === target.fromColumn;
        if (!isTopLeft && column >= target.fromColumn && column <= target.toColumn && cell.value !== null) {
          throw new ValidationError(`Merged range ${normalized} contains a value in ${cell.address}; only the top-left cell can contain a value.`);
        }
      }
    }
    this.mergedCells.push(normalized);
  }

  unmergeCells(range: string): void {
    const normalized = normalizeCellRange(range);
    this.mergedCells = this.mergedCells.filter(item => item !== normalized);
  }

  addTable(options: WorksheetTableOptions): WorksheetTable {
    if (!options || typeof options.name !== 'string' || !/^[A-Za-z_][A-Za-z0-9_.]*$/.test(options.name) || /^[A-Z]{1,3}\d+$/i.test(options.name) || ['R', 'C'].includes(options.name.toUpperCase())) {
      throw new ValidationError('Table name must start with a letter or underscore and contain only letters, numbers, underscores, and periods.');
    }
    if (!Array.isArray(options.columns) || options.columns.length === 0) throw new ValidationError(`Table ${options.name} must define at least one column.`);
    if (this.workbook.worksheets.some(sheet => sheet.tables.some(table => table.name.toLocaleLowerCase() === options.name.toLocaleLowerCase()))) {
      throw new ValidationError(`Table name already exists in this workbook: ${options.name}.`);
    }
    const normalizedRef = normalizeCellRangeAllowOneRow(options.ref);
    const range = rangeCoordinates(normalizedRef);
    const columns = options.columns.map(column => typeof column === 'string' ? { name: column } : { name: column.name });
    if (columns.length !== range.toColumn - range.fromColumn + 1) {
      throw new ValidationError(`Table ${options.name} has ${columns.length} columns but its range spans ${range.toColumn - range.fromColumn + 1} columns.`);
    }
    const seen = new Set<string>();
    columns.forEach((column, index) => {
      if (typeof column.name !== 'string' || column.name.trim().length === 0) throw new ValidationError(`Table ${options.name} column ${index + 1} must have a non-empty name.`);
      const key = column.name.toLocaleLowerCase();
      if (seen.has(key)) throw new ValidationError(`Table ${options.name} has duplicate column name: ${column.name}.`);
      seen.add(key);
      const headerCell = this.getCell(range.fromRow, range.fromColumn + index);
      if (headerCell.value !== null && headerCell.text !== column.name) {
        throw new ValidationError(`Table ${options.name} column ${index + 1} header does not match cell ${headerCell.address}.`);
      }
    });
    for (const existing of this.tables) {
      const current = rangeCoordinates(existing.ref);
      if (range.fromRow <= current.toRow && range.toRow >= current.fromRow && range.fromColumn <= current.toColumn && range.toColumn >= current.fromColumn) {
        throw new ValidationError(`Table range ${normalizedRef} overlaps table ${existing.name}.`);
      }
    }
    const style = options.style ? { ...options.style } : undefined;
    if (style?.name !== undefined && (typeof style.name !== 'string' || !isBuiltInTableStyle(style.name))) {
      throw new ValidationError(`Unsupported table style name: ${String(style.name)}.`);
    }
    for (const merged of this.mergedCells) {
      const current = rangeCoordinates(merged);
      if (range.fromRow <= current.toRow && range.toRow >= current.fromRow && range.fromColumn <= current.toColumn && range.toColumn >= current.fromColumn) {
        throw new ValidationError(`Table range ${normalizedRef} overlaps merged cells ${merged}.`);
      }
    }
    const table: WorksheetTable = {
      id: this.workbook.nextTableId(), name: options.name, ref: normalizedRef, columns,
      ...(style ? { style } : {}),
    };
    columns.forEach((column, index) => {
      const headerCell = this.getCell(range.fromRow, range.fromColumn + index);
      if (headerCell.value === null) headerCell.value = column.name;
    });
    this.tables.push(table);
    return table;
  }

  addConditionalFormatting(rule: ConditionalFormattingRule): void {
    if (!rule || (rule.type !== 'cellIs' && rule.type !== 'expression')) throw new ValidationError('Conditional formatting type must be cellIs or expression.');
    const range = normalizeSqref(rule.range);
    const formulae = typeof rule.formula === 'string' ? [rule.formula] : Array.isArray(rule.formula) ? [...rule.formula] : [];
    if (formulae.length === 0 || formulae.some(formula => typeof formula !== 'string' || formula.trim().length === 0)) {
      throw new ValidationError('Conditional formatting requires one or more non-empty formulas.');
    }
    const operators: ConditionalFormattingOperator[] = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'];
    if (rule.type === 'cellIs') {
      if (!rule.operator || !operators.includes(rule.operator)) throw new ValidationError('cellIs conditional formatting requires a supported operator.');
      const expectedFormulaCount = rule.operator === 'between' || rule.operator === 'notBetween' ? 2 : 1;
      if (formulae.length !== expectedFormulaCount) throw new ValidationError(`Conditional formatting operator ${rule.operator} requires ${expectedFormulaCount} formula value(s).`);
    } else if (formulae.length !== 1 || rule.operator !== undefined) {
      throw new ValidationError('Expression conditional formatting requires one formula and does not use an operator.');
    }
    const nextPriority = this.conditionalFormatting.reduce((max, existing) => Math.max(max, existing.priority ?? 0), 0) + 1;
    const priority = rule.priority ?? nextPriority;
    if (!Number.isInteger(priority) || priority < 1 || this.conditionalFormatting.some(existing => existing.priority === priority)) {
      throw new ValidationError(`Conditional formatting priority must be a unique positive integer: ${priority}.`);
    }
    const style = structuredClone(rule.style ?? {});
    if (Object.keys(style).some(key => !['font', 'fill', 'border'].includes(key))) {
      throw new ValidationError('Conditional formatting styles may include only font, fill, and border.');
    }
    if (Object.keys(style).length === 0) throw new ValidationError('Conditional formatting requires at least one differential style property.');
    this.conditionalFormatting.push({
      range, type: rule.type, formula: formulae, style,
      ...(rule.type === 'cellIs' ? { operator: rule.operator } : {}),
      priority,
      ...(rule.stopIfTrue !== undefined ? { stopIfTrue: rule.stopIfTrue } : {}),
    });
  }

  addImage(options: WorksheetImageOptions): WorksheetImage {
    if (!options || !(options.data instanceof Uint8Array) || options.data.byteLength === 0) {
      throw new ValidationError('Image data must be a non-empty Uint8Array.');
    }
    if (options.data.byteLength > 25 * 1024 * 1024) throw new ValidationError('An image cannot exceed 25 MiB.');
    const totalImageBytes = this.workbook.worksheets.reduce((total, sheet) => total + sheet.images.reduce((sheetTotal, image) => sheetTotal + image.data.byteLength, 0), options.data.byteLength);
    if (totalImageBytes > 50 * 1024 * 1024) throw new ResourceLimitError('Images in the workbook exceed the 50 MiB total image limit.');
    if (options.extension !== 'png' && options.extension !== 'jpeg') throw new ValidationError(`Unsupported image extension: ${options.extension}.`);
    if (!hasImageSignature(options.data, options.extension)) throw new ValidationError(`Image bytes do not match the ${options.extension} format.`);
    const range = normalizeImageRange(options.range);
    const image: WorksheetImage = {
      id: this.workbook.nextImageId(),
      range,
      extension: options.extension,
      data: options.data.slice(),
    };
    this.images.push(image);
    return image;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    this._columns.clear();
    this.columnKeys.clear();

    definitions.forEach((definition, index) => {
      const columnNumber = index + 1;
      const column = new Column(columnNumber, () => this.defaultColumnWidth);
      if (definition.key) {
        if (this.columnKeys.has(definition.key)) throw new ValidationError(`Duplicate column key: ${definition.key}.`);
        column.key = definition.key;
        this.columnKeys.set(definition.key, columnNumber);
      }
      if (definition.width !== undefined) column.width = definition.width;
      column.hidden = definition.hidden ?? false;
      column.style = { ...definition.style };
      this._columns.set(columnNumber, column);

      const headers = Array.isArray(definition.header) ? definition.header : definition.header ? [definition.header] : [];
      headers.forEach((header, headerIndex) => {
        this.getCell(headerIndex + 1, columnNumber).value = header;
      });
    });
  }

  get columnsList(): Column[] {
    return [...this._columns.values()].sort((a, b) => a.number - b.number);
  }

  getColumn(column: number | string): Column {
    let columnNumber: number;
    if (typeof column === 'number') {
      columnNumber = column;
    } else {
      const keyed = this.columnKeys.get(column);
      if (keyed !== undefined) {
        columnNumber = keyed;
      } else if (/^[A-Za-z]{1,3}$/.test(column)) {
        columnNumber = [...column.toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
      } else {
        throw new ValidationError(`Unknown column key or letter: ${column}.`);
      }
    }
    if (!Number.isInteger(columnNumber) || columnNumber < 1 || columnNumber > 16_384) {
      throw new ValidationError(`Column must be an integer from 1 to 16384; received ${columnNumber}.`);
    }
    let result = this._columns.get(columnNumber);
    if (!result) {
      result = new Column(columnNumber, () => this.defaultColumnWidth);
      this._columns.set(columnNumber, result);
    }
    return result;
  }

  getColumnKey(key: string): number | undefined {
    return this.columnKeys.get(key);
  }

  eachRow(callback: (row: Row, rowNumber: number) => void, includeEmpty = false): void {
    if (includeEmpty) {
      for (let row = 1; row <= this.rowCount; row += 1) callback(this.getRow(row), row);
      return;
    }
    for (const [rowNumber, cells] of [...this.rows].sort(([a], [b]) => a - b)) {
      if (cells.size > 0 || Object.keys(this.rowStyles.get(rowNumber) ?? {}).length > 0) {
        callback(new Row(this, rowNumber, cells, this.rowStyles.get(rowNumber) ?? {}), rowNumber);
      }
    }
  }

  eachCell(callback: (cell: Cell, rowNumber: number, columnNumber: number) => void): void {
    for (const [rowNumber, cells] of this.rows) {
      for (const [columnNumber, cell] of cells) callback(cell, rowNumber, columnNumber);
    }
  }

  setCellStyle(address: string, style: CellStyle): void {
    const match = /^([A-Za-z]{1,3})([1-9]\d*)$/.exec(address);
    if (!match) throw new ValidationError(`Invalid cell address: ${address}.`);
    const column = [...match[1]!.toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
    const row = Number(match[2]);
    Object.assign(this.getCell(row, column).style, style);
  }

  cloneTo(workbook: Workbook, id: number): Worksheet {
    const clone = new Worksheet(workbook, id, this.name, { state: this.state, tabColor: this.tabColor, defaultRowHeight: this.defaultRowHeight });
    clone.autoFilter = this.autoFilter ? { from: { ...this.autoFilter.from }, to: { ...this.autoFilter.to } } : null;
    clone.mergedCells = [...this.mergedCells];
    clone.tables.push(...this.tables.map(table => ({ ...table, columns: table.columns.map(column => ({ ...column })), ...(table.style ? { style: { ...table.style } } : {}) })));
    clone.conditionalFormatting.push(...this.conditionalFormatting.map(rule => ({ ...rule, formula: [...(typeof rule.formula === 'string' ? [rule.formula] : rule.formula)], style: structuredClone(rule.style) })));
    clone.images.push(...this.images.map(image => ({ ...image, data: image.data.slice() })));
    clone.defaultColumnWidth = this.defaultColumnWidth;
    clone.zoomScale = this.zoomScale;
    clone.showGridLines = this.showGridLines;
    clone.freezePanes = this.freezePanes ? { ...this.freezePanes } : null;
    clone.protection = this.protection ? { ...this.protection } : null;
    clone.dataValidations = this.dataValidations.map(item => ({
      address: item.address,
      validation: { ...item.validation, formulae: [...item.validation.formulae] as [string] | [string, string] },
    }));

    for (const [rowNumber, style] of this.rowStyles) clone.rowStyles.set(rowNumber, cloneStyle(style));
    for (const [columnNumber, column] of this._columns) {
      const clonedColumn = new Column(columnNumber, () => clone.defaultColumnWidth);
      if (column.key) clonedColumn.key = column.key;
      if (column.hasCustomWidth) clonedColumn.width = column.width;
      clonedColumn.hidden = column.hidden;
      clonedColumn.style = cloneStyle(column.style);
      clone._columns.set(columnNumber, clonedColumn);
      if (column.key) clone.columnKeys.set(column.key, columnNumber);
    }
    for (const [rowNumber, cells] of this.rows) {
      const clonedCells = new Map<number, Cell>();
      for (const [columnNumber, cell] of cells) {
        const clonedCell = new Cell(rowNumber, columnNumber, cell.address);
        clonedCell.value = cloneCellValue(cell.value);
        if (cell.note) clonedCell.note = { ...cell.note };
        Object.assign(clonedCell.style, cloneStyle(cell.style));
        clonedCell.dataValidation = cell.dataValidation
          ? { ...cell.dataValidation, formulae: [...cell.dataValidation.formulae] as [string] | [string, string] }
          : undefined;
        clonedCells.set(columnNumber, clonedCell);
      }
      clone.rows.set(rowNumber, clonedCells);
    }
    return clone;
  }
}

function normalizeCellRange(range: string): string {
  const parts = range.split(':');
  if (parts.length !== 2) throw new ValidationError(`Merged range must contain two cell addresses: ${range}.`);
  const first = parseCellAddress(parts[0]!);
  const second = parseCellAddress(parts[1]!);
  if (first.row > second.row || first.column > second.column) throw new ValidationError(`Merged range must be ordered from top-left to bottom-right: ${range}.`);
  if (first.row === second.row && first.column === second.column) throw new ValidationError(`Merged range must span at least two cells: ${range}.`);
  return `${columnNumberToLetters(first.column)}${first.row}:${columnNumberToLetters(second.column)}${second.row}`;
}

function normalizeCellRangeAllowOneRow(range: string): string {
  const parts = range.split(':');
  if (parts.length !== 2) throw new ValidationError(`Table range must contain two cell addresses: ${range}.`);
  const first = parseCellAddress(parts[0]!);
  const second = parseCellAddress(parts[1]!);
  if (first.row > second.row || first.column > second.column || (first.row === second.row && first.column === second.column)) {
    throw new ValidationError(`Table range must span at least two cells and be ordered from top-left to bottom-right: ${range}.`);
  }
  return `${columnNumberToLetters(first.column)}${first.row}:${columnNumberToLetters(second.column)}${second.row}`;
}

function normalizeSqref(value: string): string {
  if (typeof value !== 'string' || value.trim().length === 0) throw new ValidationError('Conditional formatting range cannot be empty.');
  return value.trim().split(/\s+/).map(reference => {
    const parts = reference.split(':');
    if (parts.length > 2) throw new ValidationError(`Invalid conditional formatting range: ${reference}.`);
    const first = parseCellAddress(parts[0]!);
    if (parts.length === 1) return `${columnNumberToLetters(first.column)}${first.row}`;
    const second = parseCellAddress(parts[1]!);
    if (first.row > second.row || first.column > second.column) throw new ValidationError(`Conditional formatting range must be ordered from top-left to bottom-right: ${reference}.`);
    return `${columnNumberToLetters(first.column)}${first.row}:${columnNumberToLetters(second.column)}${second.row}`;
  }).join(' ');
}

function normalizeImageRange(value: string): string {
  if (typeof value !== 'string' || value.trim().length === 0) throw new ValidationError('Image range cannot be empty.');
  const parts = value.split(':');
  if (parts.length > 2) throw new ValidationError(`Invalid image range: ${value}.`);
  const first = parseCellAddress(parts[0]!);
  const second = parts.length === 1 ? first : parseCellAddress(parts[1]!);
  if (first.row > second.row || first.column > second.column) throw new ValidationError(`Image range must be ordered from top-left to bottom-right: ${value}.`);
  return `${columnNumberToLetters(first.column)}${first.row}:${columnNumberToLetters(second.column)}${second.row}`;
}

function hasImageSignature(data: Uint8Array, extension: 'png' | 'jpeg'): boolean {
  if (extension === 'png') return data.length >= 8 && data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47 && data[4] === 0x0d && data[5] === 0x0a && data[6] === 0x1a && data[7] === 0x0a;
  return data.length >= 3 && data[0] === 0xff && data[1] === 0xd8 && data[2] === 0xff;
}

function parseCellAddress(address: string): { row: number; column: number } {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(address);
  if (!match) throw new ValidationError(`Invalid cell address: ${address}.`);
  const column = [...match[1]!.toUpperCase()].reduce((value, letter) => value * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(match[2]);
  assertValidCellCoordinate(row, column);
  return { row, column };
}

function rangeCoordinates(range: string): { fromRow: number; fromColumn: number; toRow: number; toColumn: number } {
  const [from, to] = range.split(':').map(parseCellAddress);
  return { fromRow: from!.row, fromColumn: from!.column, toRow: to!.row, toColumn: to!.column };
}

function isBuiltInTableStyle(name: string): boolean {
  return /^TableStyle(?:Light(?:[1-9]|1\d|2[01])|Medium(?:[1-9]|1\d|2[0-8])|Dark(?:[1-9]|1[01]))$/.test(name);
}

function cloneStyle(style: CellStyle): CellStyle {
  return {
    ...(style.font ? { font: { ...style.font, ...(style.font.color ? { color: { ...style.font.color } } : {}) } } : {}),
    ...(style.fill ? {
      fill: {
        ...style.fill,
        ...(style.fill.fgColor ? { fgColor: { ...style.fill.fgColor } } : {}),
        ...(style.fill.bgColor ? { bgColor: { ...style.fill.bgColor } } : {}),
      },
    } : {}),
    ...(style.alignment ? { alignment: { ...style.alignment } } : {}),
    ...(style.border ? { border: structuredClone(style.border) } : {}),
    ...(style.protection ? { protection: { ...style.protection } } : {}),
    ...(style.numFmt ? { numFmt: style.numFmt } : {}),
  };
}

function cloneCellValue(value: CellValue): CellValue {
  if (value instanceof Date) return new Date(value.getTime());
  if (typeof value !== 'object' || value === null) return value;
  if ('richText' in value) return { richText: value.richText.map(run => ({ ...run, ...(run.font ? { font: { ...run.font } } : {}) })) };
  return { ...value };
}
