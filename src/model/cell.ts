import { ValidationError } from '../errors.js';
import type { CellAlignment, CellBorder, CellFill, CellFont, CellNote, CellProtection, CellStyle, CellValue, DataValidation, FormulaValue, HyperlinkValue, RichTextValue } from '../types.js';

export class Cell {
  private _value: CellValue = null;
  readonly style: CellStyle = { protection: { locked: true } };
  dataValidation: DataValidation | undefined;
  private _note: CellNote | undefined;

  constructor(
    readonly row: number,
    readonly column: number,
    readonly address: string
  ) {}

  get value(): CellValue {
    return this._value;
  }

  set value(value: CellValue | undefined) {
    this._value = value ?? null;
  }

  get note(): CellNote | undefined {
    return this._note;
  }

  set note(value: CellNote | undefined) {
    if (value === undefined) {
      this._note = undefined;
      return;
    }
    if (!value || typeof value.text !== 'string') throw new ValidationError('Cell note text must be a string.');
    if (value.text.length > 32_767) throw new ValidationError('Cell note text cannot exceed 32767 characters.');
    if (value.author !== undefined && (typeof value.author !== 'string' || value.author.length > 255)) {
      throw new ValidationError('Cell note author must be a string of no more than 255 characters.');
    }
    this._note = { text: value.text, ...(value.author !== undefined ? { author: value.author } : {}) };
  }

  get text(): string {
    return cellValueToText(this._value);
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

  get numFmt(): string | undefined {
    return this.style.numFmt;
  }

  set numFmt(value: string | undefined) {
    if (value === undefined) delete this.style.numFmt;
    else this.style.numFmt = value;
  }

  get protection(): CellProtection {
    return (this.style.protection ??= { locked: true });
  }

  set protection(value: CellProtection) {
    this.style.protection = { ...value };
  }
}

export function cellValueToText(value: CellValue): string {
  if (value === null) return '';
  if (value instanceof Date) return value.toString();
  if (typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
    return String(value);
  }

  if (isRichTextValue(value)) return value.richText.map(run => run.text).join('');
  if (isHyperlinkValue(value)) return value.text;
  if (isFormulaValue(value)) return value.result == null ? '' : cellValueToText(value.result);
  return value.error;
}

function isRichTextValue(value: Exclude<CellValue, string | number | boolean | Date | null>): value is RichTextValue {
  return 'richText' in value;
}

function isHyperlinkValue(value: Exclude<CellValue, string | number | boolean | Date | null>): value is HyperlinkValue {
  return 'hyperlink' in value;
}

function isFormulaValue(value: Exclude<CellValue, string | number | boolean | Date | null>): value is FormulaValue {
  return 'formula' in value;
}

export function assertValidCellCoordinate(row: number, column: number): void {
  if (!Number.isInteger(row) || row < 1 || row > 1_048_576) {
    throw new ValidationError(`Row must be an integer from 1 to 1048576; received ${row}.`);
  }
  if (!Number.isInteger(column) || column < 1 || column > 16_384) {
    throw new ValidationError(`Column must be an integer from 1 to 16384; received ${column}.`);
  }
}

export function columnNumberToLetters(column: number): string {
  if (!Number.isInteger(column) || column < 1 || column > 16_384) {
    throw new ValidationError(`Column must be an integer from 1 to 16384; received ${column}.`);
  }

  let remaining = column;
  let result = '';
  while (remaining > 0) {
    const remainder = (remaining - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return result;
}
