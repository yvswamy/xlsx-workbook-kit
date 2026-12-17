export interface WorkbookProperties {
  creator?: string;
  lastModifiedBy?: string;
  title?: string;
  subject?: string;
  description?: string;
  keywords?: string;
  category?: string;
  company?: string;
  created?: Date;
  modified?: Date;
}

export interface RichTextRun {
  text: string;
  font?: CellFont;
}

export interface RichTextValue {
  richText: RichTextRun[];
}

export interface FormulaValue {
  formula: string;
  result?: string | number | boolean | Date | null;
  shareType?: 'shared' | 'array';
  ref?: string;
  sharedFormula?: string;
}

export interface HyperlinkValue {
  text: string;
  /** External address, mailto: URI, or an Excel workbook location such as #Summary!A1. */
  hyperlink: string;
  tooltip?: string;
}

export interface ErrorValue {
  error: string;
}

export type CellValue =
  | string
  | number
  | boolean
  | Date
  | null
  | RichTextValue
  | FormulaValue
  | HyperlinkValue
  | ErrorValue;

export interface CellFont {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | 'single' | 'double';
  color?: { argb?: string; theme?: number; indexed?: number };
}

export interface CellFill {
  type: 'pattern';
  pattern: 'none' | 'solid' | string;
  fgColor?: { argb?: string; theme?: number; indexed?: number };
  bgColor?: { argb?: string; theme?: number; indexed?: number };
}

export interface CellAlignment {
  horizontal?: 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  vertical?: 'top' | 'middle' | 'bottom' | 'justify' | 'distributed';
  wrapText?: boolean;
  textRotation?: number;
  /** Indentation level from 0 to 250. Use 0 to remove indentation. */
  indent?: number;
}

export interface CellProtection {
  locked?: boolean;
  hidden?: boolean;
}

export type BorderLineStyle =
  | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair'
  | 'mediumDashed' | 'dashDot' | 'mediumDashDot' | 'dashDotDot'
  | 'mediumDashDotDot' | 'slantDashDot';

export interface CellBorderSide {
  style?: BorderLineStyle;
  color?: { argb?: string; theme?: number; indexed?: number };
}

export interface CellBorder {
  left?: CellBorderSide;
  right?: CellBorderSide;
  top?: CellBorderSide;
  bottom?: CellBorderSide;
}

export interface CellStyle {
  numFmt?: string;
  font?: CellFont;
  fill?: CellFill;
  alignment?: CellAlignment;
  border?: CellBorder;
  protection?: CellProtection;
}

export interface WorksheetProtectionOptions {
  password?: string;
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
}

export interface CellAddress {
  row: number;
  column: number;
}

export interface AutoFilterRange {
  from: CellAddress;
  to: CellAddress;
}

export interface TableColumn {
  name: string;
}

export interface TableStyleOptions {
  name?: string;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
}

/** Creates an Excel table over existing worksheet cells. The first row is the header row. */
export interface WorksheetTableOptions {
  name: string;
  ref: string;
  columns: readonly (string | TableColumn)[];
  style?: TableStyleOptions;
}

export interface WorksheetTable extends WorksheetTableOptions {
  id: number;
  columns: TableColumn[];
}

export type ConditionalFormattingOperator =
  | 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'lessThan'
  | 'greaterThanOrEqual' | 'lessThanOrEqual';

export interface ConditionalFormattingRule {
  range: string;
  type: 'cellIs' | 'expression';
  formula: string | readonly string[];
  operator?: ConditionalFormattingOperator;
  style: Pick<CellStyle, 'font' | 'fill' | 'border'>;
  priority?: number;
  stopIfTrue?: boolean;
}

export type ImageExtension = 'png' | 'jpeg';

export interface WorksheetImageOptions {
  /** Cell range occupied by the image, for example `B2:E8`. */
  range: string;
  data: Uint8Array;
  extension: ImageExtension;
}

export interface WorksheetImage extends WorksheetImageOptions {
  id: number;
}

export interface CellNote {
  text: string;
  author?: string;
}

export interface ListDataValidation {
  type: 'list';
  allowBlank?: boolean;
  formulae: [string] | [string, string];
  showInputMessage?: boolean;
  showErrorMessage?: boolean;
  errorStyle?: 'stop' | 'warning' | 'information';
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
}

export type DataValidationOperator =
  | 'between' | 'notBetween' | 'equal' | 'notEqual'
  | 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual';

export interface ConstraintDataValidation {
  type: 'whole' | 'decimal' | 'date' | 'textLength';
  operator: DataValidationOperator;
  allowBlank?: boolean;
  formulae: [string] | [string, string];
  showInputMessage?: boolean;
  showErrorMessage?: boolean;
  errorStyle?: 'stop' | 'warning' | 'information';
  errorTitle?: string;
  error?: string;
  promptTitle?: string;
  prompt?: string;
}

export type DataValidation = ListDataValidation | ConstraintDataValidation;

export interface FreezePanes {
  rows?: number;
  columns?: number;
}

/** Specify one color source and an optional tint from -1 to 1. */
export interface WorksheetTabColor {
  argb?: string;
  theme?: number;
  indexed?: number;
  auto?: true;
  tint?: number;
}

export interface WorksheetOptions {
  /** Initial worksheet zoom percentage, from 10 to 400. Defaults to 100. */
  zoomScale?: number;
  /** Show gridlines on screen. Defaults to true. */
  showGridLines?: boolean;
  tabColor?: WorksheetTabColor | null;
  state?: 'visible' | 'hidden' | 'veryHidden';
  /** Worksheet default row height in points, from 0 to 409.5. Defaults to 15. */
  defaultRowHeight?: number;
  /** Default XLSX column width for columns without an explicit width. */
  defaultColumnWidth?: number;
}

export interface ColumnDefinition {
  key?: string;
  header?: string | string[];
  width?: number;
  hidden?: boolean;
  style?: CellStyle;
}
