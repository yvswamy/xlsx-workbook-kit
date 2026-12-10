import { ValidationError } from '../errors.js';
import type { WorksheetOptions } from '../types.js';
import { XlsxWriter } from '../io/xlsx-writer.js';
import { Worksheet } from './worksheet.js';

export class Workbook {
  private readonly worksheetList: Worksheet[] = [];
  readonly xlsx = new XlsxWriter(this);

  addWorksheet(name: string, options: WorksheetOptions = {}): Worksheet {
    this.assertAvailableWorksheetName(name);
    const worksheet = new Worksheet(this, this.worksheetList.length + 1, name, options);
    this.worksheetList.push(worksheet);
    return worksheet;
  }

  get worksheets(): readonly Worksheet[] {
    return [...this.worksheetList];
  }

  getWorksheet(idOrName: number | string): Worksheet | undefined {
    if (typeof idOrName === 'number') return this.worksheetList.find(worksheet => worksheet.id === idOrName);
    return this.worksheetList.find(worksheet => worksheet.name.toLocaleLowerCase() === idOrName.toLocaleLowerCase());
  }

  nextTableId(): number {
    let max = 0;
    for (const worksheet of this.worksheetList) {
      for (const table of worksheet.tables) max = Math.max(max, table.id);
    }
    return max + 1;
  }

  nextImageId(): number {
    let max = 0;
    for (const worksheet of this.worksheetList) {
      for (const image of worksheet.images) max = Math.max(max, image.id);
    }
    return max + 1;
  }

  replaceWith(source: Workbook): void {
    this.worksheetList.length = 0;
    source.worksheets.forEach((worksheet, index) => {
      this.worksheetList.push(worksheet.cloneTo(this, index + 1));
    });
  }

  assertAvailableWorksheetName(name: string, excluding?: Worksheet): void {
    if (typeof name !== 'string' || name.length === 0) throw new ValidationError('Worksheet name cannot be empty.');
    if (name.length > 31) throw new ValidationError('Worksheet name cannot exceed 31 characters.');
    if (/[*?:/\\[\]]/.test(name)) throw new ValidationError(`Worksheet name contains an invalid character: ${name}.`);
    if (name.startsWith("'") || name.endsWith("'")) throw new ValidationError('Worksheet name cannot start or end with a single quote.');
    if (name.toLocaleLowerCase() === 'history') throw new ValidationError('The worksheet name "History" is reserved.');
    const duplicate = this.worksheetList.find(
      worksheet => worksheet !== excluding && worksheet.name.toLocaleLowerCase() === name.toLocaleLowerCase()
    );
    if (duplicate) throw new ValidationError(`Worksheet name already exists: ${name}.`);
  }
}
