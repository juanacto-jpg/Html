export type FieldType =
  | 'text'
  | 'select'
  | 'boolean'
  | 'number'
  | 'currency'
  | 'percent'
  | 'date'
  | 'textarea'
  | 'formula';

export type CellValue = string | number | boolean | null;

export type OptionSource = 'excel-dv' | 'inferred' | 'manual';

export interface HeaderField {
  id: string;
  label: string;
  value: CellValue;
  rowIndex: number;
  labelColIndex: number;
  valueColIndex: number;
  type: FieldType;
  options: string[];
  optionSource?: OptionSource;
  formula?: string;
  numFmt?: string;
}

export interface ColumnSchema {
  id: string;
  key: string;
  colIndex: number;
  colLetter: string;
  label: string;
  type: FieldType;
  options: string[];
  optionSource?: OptionSource;
  formulaTemplate?: string;
  numFmt?: string;
  width?: number;
  align: 'left' | 'center' | 'right';
}

export type SheetRowKind = 'section' | 'data' | 'total';

export interface SheetRow {
  id: string;
  kind: SheetRowKind;
  sectionTitle?: string;
  originalRowIndex: number;
  cells: Record<string, CellValue>;
  formulas?: Record<string, string>;
}

export interface SheetSchema {
  id: string;
  name: string;
  isCatalogSheet: boolean;
  titleBanner?: string;
  headerFields: HeaderField[];
  tableHeaderRowIndex: number;
  columns: ColumnSchema[];
  rows: SheetRow[];
  colCount: number;
  merges: string[];
}

export type SourceFormat = 'xlsx' | 'xls' | 'csv' | 'template';

export interface WorkbookApp {
  id: string;
  fileName: string;
  title: string;
  importedAt: number;
  updatedAt: number;
  sourceFormat: SourceFormat;
  sheets: SheetSchema[];
}

export type WorkspaceViewMode = 'app' | 'grid' | 'structure';

export type PdfExportScope = 'active-sheet' | 'all-sheets';
