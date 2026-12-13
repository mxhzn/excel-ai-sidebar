export type ContextScope = 'selection' | 'sheet';

export type CellValue = string | number | boolean | null;

export interface WorkbookContext {
  isMockHost: boolean;
  workbookName: string;
  activeSheetName: string;
  sheetNames: string[];
  selectedAddress: string;
  usedRangeAddress: string;
  scope: ContextScope;
  attachedAddress: string;
  headers: string[];
  rowCount: number;
  columnCount: number;
  truncated: boolean;
  valuesPreview: CellValue[][];
  formulasPreview: CellValue[][];
}

export interface RangeSnapshot {
  sheetName: string;
  address: string;
  values: CellValue[][];
  formulas: CellValue[][];
}

export interface UndoSnapshot {
  id: string;
  timestamp: number;
  description: string;
  createdSheets: string[];
  ranges: RangeSnapshot[];
}
