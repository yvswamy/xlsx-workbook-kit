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

export interface WorksheetOptions {
  state?: 'visible' | 'hidden' | 'veryHidden';
  defaultRowHeight?: number;
}

export interface ColumnDefinition {
  key?: string;
  header?: string | string[];
  width?: number;
  hidden?: boolean;
  style?: CellStyle;
}
