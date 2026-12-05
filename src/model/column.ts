import { columnNumberToLetters } from './cell.js';
import type { CellAlignment, CellBorder, CellFill, CellFont, CellStyle } from '../types.js';

export class Column {
  key?: string;
  width = 9;
  hidden = false;
  style: CellStyle = {};

  constructor(readonly number: number) {}

  get letter(): string {
    return columnNumberToLetters(this.number);
  }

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
}
