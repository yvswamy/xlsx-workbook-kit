import { ValidationError } from '../errors.js';
import type { CellStyle, WorksheetTabColor } from '../types.js';

interface StyleRecord {
  style: CellStyle;
  fontId: number;
  fillId: number;
  borderId: number;
  numFmtId: number;
}

const BUILTIN_NUM_FORMATS = new Map<string, number>([
  ['0', 1], ['0.00', 2], ['#,##0', 3], ['#,##0.00', 4],
  ['0%', 9], ['0.00%', 10], ['0.00E+00', 11], ['# ?/?', 12], ['# ??/??', 13],
  ['m/d/yy', 14], ['d-mmm-yy', 15], ['d-mmm', 16], ['mmm-yy', 17],
  ['h:mm AM/PM', 18], ['h:mm:ss AM/PM', 19], ['h:mm', 20], ['h:mm:ss', 21],
  ['m/d/yy h:mm', 22], ['#,##0 ;(#,##0)', 37], ['#,##0 ;[Red](#,##0)', 38],
  ['#,##0.00;(#,##0.00)', 39], ['#,##0.00;[Red](#,##0.00)', 40],
  ['mm:ss', 45], ['[h]:mm:ss', 46], ['mmss.0', 47], ['##0.0E+0', 48], ['@', 49],
]);

export class StyleRegistry {
  private readonly styleRecords: StyleRecord[] = [{ style: {}, fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }];
  private readonly styleIds = new Map<string, number>([['{}', 0]]);
  private readonly fonts: Array<CellStyle['font']> = [{}];
  private readonly fontIds = new Map<string, number>([['{}', 0]]);
  private readonly fills: Array<CellStyle['fill']> = [undefined, { type: 'pattern', pattern: 'gray125' }];
  private readonly fillIds = new Map<string, number>([['{"pattern":"none","type":"pattern"}', 0], ['{"pattern":"gray125","type":"pattern"}', 1]]);
  private readonly borders: NonNullable<CellStyle['border']>[] = [{}];
  private readonly borderIds = new Map<string, number>([['{}', 0]]);
  private readonly customFormats: string[] = [];
  private readonly numFmtIds = new Map<string, number>();
  private readonly differentialStyles: Array<Pick<CellStyle, 'font' | 'fill' | 'border'>> = [];
  private readonly differentialStyleIds = new Map<string, number>();

  registerDifferential(style: Pick<CellStyle, 'font' | 'fill' | 'border'>): number {
    const normalized = structuredClone(style);
    const key = JSON.stringify(normalized);
    const existing = this.differentialStyleIds.get(key);
    if (existing !== undefined) return existing;
    const id = this.differentialStyles.length;
    this.differentialStyles.push(normalized);
    this.differentialStyleIds.set(key, id);
    return id;
  }

  register(style: CellStyle | undefined): number {
    const normalized = normalizeStyle(style);
    const key = JSON.stringify(normalized);
    const prior = this.styleIds.get(key);
    if (prior !== undefined) return prior;

    const fontId = this.registerFont(normalized.font);
    const fillId = this.registerFill(normalized.fill);
    const borderId = this.registerBorder(normalized.border);
    const numFmtId = this.registerNumFmt(normalized.numFmt);
    const id = this.styleRecords.length;
    this.styleRecords.push({ style: normalized, fontId, fillId, borderId, numFmtId });
    this.styleIds.set(key, id);
    return id;
  }

  toXml(): string {
    const numFmts = this.customFormats.length
      ? `<numFmts count="${this.customFormats.length}">${this.customFormats.map((format, index) => `<numFmt numFmtId="${164 + index}" formatCode="${escapeAttribute(format)}"/>`).join('')}</numFmts>`
      : '<numFmts count="0"/>';
    const fonts = this.fonts.map((font, index) => index === 0
      ? '<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'
      : fontXml(font ?? {})).join('');
    const fills = this.fills.map((fill, index) => index === 0
      ? '<fill><patternFill patternType="none"/></fill>'
      : index === 1
        ? '<fill><patternFill patternType="gray125"/></fill>'
        : fillXml(fill!)).join('');
    const borders = this.borders.map(borderXml).join('');
    const cellXfs = this.styleRecords.map(record => styleXml(record)).join('');
    const dxfs = this.differentialStyles.map(style => `<dxf>${style.font ? fontXml(style.font) : ''}${style.fill ? fillXml(style.fill) : ''}${style.border ? borderXml(style.border) : ''}</dxf>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${numFmts}<fonts count="${this.fonts.length}">${fonts}</fonts><fills count="${this.fills.length}">${fills}</fills><borders count="${this.borders.length}">${borders}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${this.styleRecords.length}">${cellXfs}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="${this.differentialStyles.length}">${dxfs}</dxfs></styleSheet>`;
  }

  private registerFont(font: CellStyle['font']): number {
    if (!font || Object.keys(font).length === 0) return 0;
    const key = JSON.stringify(font);
    const prior = this.fontIds.get(key);
    if (prior !== undefined) return prior;
    const id = this.fonts.length;
    this.fonts.push(font);
    this.fontIds.set(key, id);
    return id;
  }

  private registerFill(fill: CellStyle['fill']): number {
    if (!fill || (fill.pattern === 'none' && !fill.fgColor && !fill.bgColor)) return 0;
    const key = JSON.stringify(fill);
    const prior = this.fillIds.get(key);
    if (prior !== undefined) return prior;
    const id = this.fills.length;
    this.fills.push(fill);
    this.fillIds.set(key, id);
    return id;
  }

  private registerNumFmt(format: string | undefined): number {
    if (!format) return 0;
    const builtin = BUILTIN_NUM_FORMATS.get(format);
    if (builtin !== undefined) return builtin;
    const prior = this.numFmtIds.get(format);
    if (prior !== undefined) return prior;
    const id = 164 + this.customFormats.length;
    this.customFormats.push(format);
    this.numFmtIds.set(format, id);
    return id;
  }

  private registerBorder(border: CellStyle['border']): number {
    if (!border || Object.keys(border).length === 0) return 0;
    const normalized = structuredClone(border);
    const key = JSON.stringify(normalized);
    const prior = this.borderIds.get(key);
    if (prior !== undefined) return prior;
    const id = this.borders.length;
    this.borders.push(normalized);
    this.borderIds.set(key, id);
    return id;
  }
}

function normalizeStyle(style: CellStyle | undefined): CellStyle {
  const normalized: CellStyle = {};
  if (style?.font && Object.keys(style.font).length) normalized.font = { ...style.font };
  if (style?.fill && !(style.fill.pattern === 'none' && !style.fill.fgColor && !style.fill.bgColor)) {
    normalized.fill = { ...style.fill };
  }
  if (style?.numFmt) normalized.numFmt = style.numFmt;
  if (style?.alignment && Object.keys(style.alignment).length) {
    normalized.alignment = { ...style.alignment };
    const { indent } = normalized.alignment;
    if (indent !== undefined && (!Number.isInteger(indent) || indent < 0 || indent > 250)) {
      throw new ValidationError('Alignment indent must be an integer from 0 to 250.');
    }
  }
  if (style?.border && Object.keys(style.border).length) normalized.border = structuredClone(style.border);
  if (style?.protection && (style.protection.locked === false || style.protection.hidden === true)) {
    normalized.protection = { ...style.protection };
  }
  return normalized;
}

function styleXml(record: StyleRecord): string {
  const { style, fontId, fillId, borderId, numFmtId } = record;
  const attrs = `numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`;
  const applies = `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${style.alignment ? ' applyAlignment="1"' : ''}${style.protection ? ' applyProtection="1"' : ''}`;
  const alignment = style.alignment ? alignmentXml(style.alignment) : '';
  const protection = style.protection ? protectionXml(style.protection) : '';
  return `<xf ${attrs}${applies}>${alignment}${protection}</xf>`;
}

function borderXml(border: NonNullable<CellStyle['border']>): string {
  const sideNames = ['left', 'right', 'top', 'bottom'] as const;
  const sides = sideNames.map(name => {
    const side = border[name];
    if (!side) return `<${name}/>`;
    if (side.style && !['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'].includes(side.style)) {
      throw new ValidationError(`Unsupported cell border style: ${side.style}.`);
    }
    const style = side.style ? ` style="${side.style}"` : '';
    const color = side.color ? colorXml('color', side.color) : '';
    return `<${name}${style}>${color}</${name}>`;
  }).join('');
  return `<border>${sides}<diagonal/></border>`;
}

function fontXml(font: NonNullable<CellStyle['font']>): string {
  const parts: string[] = [];
  if (font.bold) parts.push('<b/>');
  if (font.italic) parts.push('<i/>');
  if (font.underline) parts.push(`<u${font.underline === true || font.underline === 'single' ? '' : ` val="${font.underline}"`}/>`);
  if (font.size !== undefined) parts.push(`<sz val="${font.size}"/>`);
  if (font.color) parts.push(colorXml('color', font.color));
  if (font.name) parts.push(`<name val="${escapeAttribute(font.name)}"/>`);
  return `<font>${parts.join('')}</font>`;
}

function fillXml(fill: NonNullable<CellStyle['fill']>): string {
  return `<fill><patternFill patternType="${escapeAttribute(fill.pattern)}">${fill.fgColor ? colorXml('fgColor', fill.fgColor) : ''}${fill.bgColor ? colorXml('bgColor', fill.bgColor) : ''}</patternFill></fill>`;
}

export function colorXml(tag: string, color: WorksheetTabColor): string {
  const attrs = color.argb !== undefined ? ` rgb="${escapeAttribute(color.argb)}"`
    : color.theme !== undefined ? ` theme="${color.theme}"`
      : color.indexed !== undefined ? ` indexed="${color.indexed}"` : '';
  const auto = tag === 'tabColor' && color.auto ? ' auto="1"' : '';
  const tint = tag === 'tabColor' && color.tint !== undefined ? ` tint="${color.tint}"` : '';
  return `<${tag}${attrs}${auto}${tint}/>`;
}

function alignmentXml(alignment: NonNullable<CellStyle['alignment']>): string {
  const attrs: string[] = [];
  if (alignment.horizontal) attrs.push(`horizontal="${alignment.horizontal}"`);
  if (alignment.vertical) attrs.push(`vertical="${alignment.vertical === 'middle' ? 'center' : alignment.vertical}"`);
  if (alignment.wrapText !== undefined) attrs.push(`wrapText="${alignment.wrapText ? 1 : 0}"`);
  if (alignment.textRotation !== undefined) {
    const rotation = alignment.textRotation < 0 ? 90 - alignment.textRotation : alignment.textRotation;
    attrs.push(`textRotation="${rotation}"`);
  }
  if (alignment.indent !== undefined) attrs.push(`indent="${alignment.indent}"`);
  return `<alignment ${attrs.join(' ')}/>`;
}

function protectionXml(protection: NonNullable<CellStyle['protection']>): string {
  const attrs: string[] = [];
  if (protection.locked === false) attrs.push('locked="0"');
  if (protection.hidden === true) attrs.push('hidden="1"');
  return `<protection ${attrs.join(' ')}/>`;
}

function escapeAttribute(value: string): string {
  for (const character of value) {
    const codePoint = character.codePointAt(0)!;
    const isAllowed = codePoint === 0x9 || codePoint === 0xa || codePoint === 0xd ||
      (codePoint >= 0x20 && codePoint <= 0xd7ff) ||
      (codePoint >= 0xe000 && codePoint <= 0xfffd) ||
      (codePoint >= 0x10000 && codePoint <= 0x10ffff);
    if (!isAllowed) throw new ValidationError('Workbook style contains a character that is not allowed in XML.');
  }
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}
