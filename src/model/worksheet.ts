import { ValidationError } from '../errors.js';
import type { AutoFilterRange, CellStyle, CellValue, ColumnDefinition, DataValidation, FreezePanes, WorksheetOptions, WorksheetProtectionOptions } from '../types.js';
import { assertValidCellCoordinate, Cell, columnNumberToLetters } from './cell.js';
import { Column } from './column.js';
import { Row } from './row.js';
import type { Workbook } from './workbook.js';

export class Worksheet {
  private readonly rows = new Map<number, Map<number, Cell>>();
  private readonly rowStyles = new Map<number, CellStyle>();
  private readonly _columns = new Map<number, Column>();
  private readonly columnKeys = new Map<string, number>();
  private _name: string;
  private _state: 'visible' | 'hidden' | 'veryHidden';
  autoFilter: AutoFilterRange | null = null;
  protection: WorksheetProtectionOptions | null = null;
  dataValidations: Array<{ address: string; validation: DataValidation }> = [];
  freezePanes: FreezePanes | null = null;
  defaultRowHeight = 15;

  constructor(
    readonly workbook: Workbook,
    readonly id: number,
    name: string,
    options: WorksheetOptions = {}
  ) {
    this._name = name;
    this._state = options.state ?? 'visible';
    this.defaultRowHeight = options.defaultRowHeight ?? 15;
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
    this._state = value;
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

  set columns(definitions: readonly ColumnDefinition[]) {
    this._columns.clear();
    this.columnKeys.clear();

    definitions.forEach((definition, index) => {
      const columnNumber = index + 1;
      const column = new Column(columnNumber);
      if (definition.key) {
        if (this.columnKeys.has(definition.key)) throw new ValidationError(`Duplicate column key: ${definition.key}.`);
        column.key = definition.key;
        this.columnKeys.set(definition.key, columnNumber);
      }
      column.width = definition.width ?? column.width;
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
      result = new Column(columnNumber);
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
    const clone = new Worksheet(workbook, id, this.name, { state: this.state, defaultRowHeight: this.defaultRowHeight });
    clone.autoFilter = this.autoFilter ? { from: { ...this.autoFilter.from }, to: { ...this.autoFilter.to } } : null;
    clone.freezePanes = this.freezePanes ? { ...this.freezePanes } : null;
    clone.protection = this.protection ? { ...this.protection } : null;
    clone.dataValidations = this.dataValidations.map(item => ({
      address: item.address,
      validation: { ...item.validation, formulae: [...item.validation.formulae] as [string] | [string, string] },
    }));

    for (const [rowNumber, style] of this.rowStyles) clone.rowStyles.set(rowNumber, cloneStyle(style));
    for (const [columnNumber, column] of this._columns) {
      const clonedColumn = new Column(columnNumber);
      if (column.key) clonedColumn.key = column.key;
      clonedColumn.width = column.width;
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
