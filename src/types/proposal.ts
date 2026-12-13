import type { CellValue } from './excel';

export type ActionType =
  | 'UPDATE_CELLS'
  | 'FORMAT_RANGE'
  | 'CREATE_SHEET'
  | 'ADD_CHART'
  | 'SORT_FILTER';

export interface UpdateCellsAction {
  type: 'UPDATE_CELLS';
  sheetName?: string;
  targetRange: string;
  description: string;
  values: CellValue[][];
  beforeValues?: CellValue[][];
  beforeFormulas?: CellValue[][];
}

export interface RangeFormatSpec {
  bold?: boolean;
  italic?: boolean;
  fontColor?: string;
  fillColor?: string;
  numberFormat?: string;
  horizontalAlignment?: 'Left' | 'Center' | 'Right';
  autoFitColumns?: boolean;
  autoFitRows?: boolean;
  borders?: boolean;
}

export interface FormatRangeAction {
  type: 'FORMAT_RANGE';
  sheetName?: string;
  targetRange: string;
  description: string;
  format: RangeFormatSpec;
}

export interface CreateSheetAction {
  type: 'CREATE_SHEET';
  sheetName: string;
  activate?: boolean;
  description: string;
  headers?: string[];
  rows?: CellValue[][];
}

export type SupportedChartType =
  | 'ColumnClustered'
  | 'BarClustered'
  | 'Line'
  | 'Pie'
  | 'Area';

export interface AddChartAction {
  type: 'ADD_CHART';
  sheetName?: string;
  chartType: SupportedChartType;
  dataRange: string;
  title?: string;
  positionRange?: string;
  seriesBy?: 'Auto' | 'Columns' | 'Rows';
  description: string;
}

export interface SortFieldSpec {
  columnIndex: number;
  ascending: boolean;
}

export interface FilterCriteriaSpec {
  columnIndex: number;
  values?: string[];
  criterion1?: string;
}

export interface SortFilterAction {
  type: 'SORT_FILTER';
  sheetName?: string;
  targetRange: string;
  description: string;
  sortBy?: SortFieldSpec[];
  applyAutoFilter?: boolean;
  filterCriteria?: FilterCriteriaSpec;
}

export type ExcelAction =
  | UpdateCellsAction
  | FormatRangeAction
  | CreateSheetAction
  | AddChartAction
  | SortFilterAction;

export interface ProposalPlan {
  explanation: string;
  summary?: string;
  actions: ExcelAction[];
}

export type ProposalStatus =
  | 'pending'
  | 'applying'
  | 'applied'
  | 'rejected'
  | 'reverted'
  | 'error';
