import { Cell } from './cell.js';
import type { Worksheet } from './worksheet.js';
import type { CellAlignment, CellBorder, CellFill, CellFont, CellStyle, CellValue } from '../types.js';

export class Row {
  constructor(
    readonly worksheet: Worksheet,
    readonly number: number,
    private readonly cells: Map<number, Cell>,
    readonly style: CellStyle
  ) {}

  get font(): CellFont | undefined {
    return this.style.font;
  }

  set font(value: CellFont | undefined) {
    if (value === undefined) delete this.style.font;
    else this.style.font = value;
  }

  get fill(): CellFill | undefined {
    return this.style.fill;
  }

  set fill(value: CellFill | undefined) {
    if (value === undefined) delete this.style.fill;
    else this.style.fill = value;
  }

  get alignment(): CellAlignment | undefined {
    return this.style.alignment;
  }

  set alignment(value: CellAlignment | undefined) {
    if (value === undefined) delete this.style.alignment;
    else this.style.alignment = value;
  }

  get border(): CellBorder | undefined {
    return this.style.border;
  }

  set border(value: CellBorder | undefined) {
    if (value === undefined) delete this.style.border;
    else this.style.border = value;
  }

  getCell(column: number): Cell {
    return this.worksheet.getCell(this.number, column);
  }

  eachCell(callback: (cell: Cell, columnNumber: number) => void, includeEmpty = false): void {
    if (includeEmpty) {
      for (let column = 1; column <= this.worksheet.columnCount; column += 1) {
        callback(this.getCell(column), column);
      }
      return;
    }

    for (const [column, cell] of this.cells) {
      callback(cell, column);
    }
  }

  get values(): Array<CellValue | undefined> {
    const maxColumn = Math.max(this.worksheet.columnCount, ...this.cells.keys(), 0);
    const values: Array<CellValue | undefined> = new Array(maxColumn + 1);
    for (const [column, cell] of this.cells) values[column] = cell.value;
    return values;
  }

  set values(values: readonly (CellValue | undefined)[]) {
    values.forEach((value, index) => {
      if (index > 0 && value !== undefined) this.getCell(index).value = value;
    });
  }
}
