import type {
  CellValue,
  ContextScope,
  RangeSnapshot,
  UndoSnapshot,
  WorkbookContext,
} from '../../types/excel';
import type {
  AddChartAction,
  CreateSheetAction,
  ExcelAction,
  FormatRangeAction,
  SortFilterAction,
  SupportedChartType,
  UpdateCellsAction,
} from '../../types/proposal';
import {
  mergeRestoreMatrix,
  normalizeMatrixToShape,
  parseA1Bounds,
  splitSheetAndRange,
} from './rangeUtils';

const MAX_CONTEXT_ROWS = 60;
const MAX_CONTEXT_COLS = 20;

// Lightweight in-memory fallback workbook when previewed outside Excel (regular browser)
const mockWorkbookState: {
  activeSheet: string;
  selectedAddress: string;
  sheets: Record<string, CellValue[][]>;
} = {
  activeSheet: 'Sales',
  selectedAddress: 'A1:D6',
  sheets: {
    Sales: [
      ['Region', 'Product', 'Units', 'Revenue'],
      ['North', 'Widget A', 120, 3600],
      ['South', 'Widget B', 85, 2975],
      ['East', 'Widget A', 140, 4200],
      ['West', 'Widget C', 64, 2560],
      ['North', 'Widget C', 95, 3800],
    ],
  },
};

export function isExcelHostAvailable(): boolean {
  return typeof Excel !== 'undefined' && typeof Excel.run === 'function';
}

export async function initializeOfficeHost(): Promise<{
  inExcel: boolean;
  hostName: string;
}> {
  if (typeof Office === 'undefined' || typeof Office.onReady !== 'function') {
    return { inExcel: false, hostName: 'Browser Preview' };
  }

  try {
    const info = await Promise.race([
      Office.onReady(),
      new Promise<null>((resolve) => setTimeout(() => resolve(null), 2500)),
    ]);

    if (info && info.host === Office.HostType.Excel && isExcelHostAvailable()) {
      return { inExcel: true, hostName: 'Microsoft Excel' };
    }
    return {
      inExcel: isExcelHostAvailable(),
      hostName: info?.host ? String(info.host) : 'Browser Preview',
    };
  } catch {
    return { inExcel: isExcelHostAvailable(), hostName: 'Browser Preview' };
  }
}

function toCellMatrix(raw: unknown[][]): CellValue[][] {
  return raw.map((row) =>
    row.map((cell) => {
      if (
        cell === null ||
        typeof cell === 'string' ||
        typeof cell === 'number' ||
        typeof cell === 'boolean'
      ) {
        return cell;
      }
      return cell === undefined ? null : String(cell);
    })
  );
}

function resolveSheet(
  context: Excel.RequestContext,
  sheetName?: string
): Excel.Worksheet {
  if (sheetName) {
    return context.workbook.worksheets.getItem(sheetName);
  }
  return context.workbook.worksheets.getActiveWorksheet();
}

export async function readWorkbookContext(scope: ContextScope): Promise<WorkbookContext> {
  if (!isExcelHostAvailable()) {
    const sheetData = mockWorkbookState.sheets[mockWorkbookState.activeSheet] ?? [];
    const maxRow = sheetData.length;
    const maxCol = sheetData[0]?.length ?? 0;
    const usedAddr = maxRow > 0 ? `A1:${String.fromCharCode(64 + maxCol)}${maxRow}` : 'A1';
    const attached =
      scope === 'selection'
        ? `${mockWorkbookState.activeSheet}!${mockWorkbookState.selectedAddress}`
        : `${mockWorkbookState.activeSheet}!${usedAddr}`;

    return {
      isMockHost: true,
      workbookName: 'Demo_Workbook.xlsx',
      activeSheetName: mockWorkbookState.activeSheet,
      sheetNames: Object.keys(mockWorkbookState.sheets),
      selectedAddress: mockWorkbookState.selectedAddress,
      usedRangeAddress: usedAddr,
      scope,
      attachedAddress: attached,
      headers: (sheetData[0] ?? []).map((v) => String(v ?? '')),
      rowCount: maxRow,
      columnCount: maxCol,
      truncated: false,
      valuesPreview: sheetData.map((row) => [...row]),
      formulasPreview: sheetData.map((row) => [...row]),
    };
  }

  return Excel.run(async (context) => {
    const workbook = context.workbook;
    const sheets = workbook.worksheets;
    const activeSheet = sheets.getActiveWorksheet();
    const selectedRange = workbook.getSelectedRange();
    const usedRange = activeSheet.getUsedRangeOrNullObject();

    sheets.load('items/name');
    activeSheet.load('name');
    selectedRange.load(['address', 'rowCount', 'columnCount']);
    usedRange.load(['isNullObject', 'address', 'rowCount', 'columnCount']);
    workbook.load('name');

    await context.sync();

    const activeSheetName = activeSheet.name;
    const sheetNames = sheets.items.map((s) => s.name);
    const selectedAddress = splitSheetAndRange(selectedRange.address).rangeAddress;
    const usedRangeAddress = usedRange.isNullObject
      ? 'A1'
      : splitSheetAndRange(usedRange.address).rangeAddress;

    const sourceRange =
      scope === 'selection'
        ? selectedRange
        : usedRange.isNullObject
          ? activeSheet.getRange('A1')
          : usedRange;

    const fullRows = scope === 'selection' ? selectedRange.rowCount : usedRange.isNullObject ? 1 : usedRange.rowCount;
    const fullCols = scope === 'selection' ? selectedRange.columnCount : usedRange.isNullObject ? 1 : usedRange.columnCount;

    const clippedRows = Math.min(Math.max(fullRows, 1), MAX_CONTEXT_ROWS);
    const clippedCols = Math.min(Math.max(fullCols, 1), MAX_CONTEXT_COLS);
    const truncated = fullRows > MAX_CONTEXT_ROWS || fullCols > MAX_CONTEXT_COLS;

    const previewRange = sourceRange
      .getCell(0, 0)
      .getResizedRange(clippedRows - 1, clippedCols - 1);
    previewRange.load(['address', 'values', 'formulas']);
    await context.sync();

    const valuesPreview = toCellMatrix(previewRange.values);
    const formulasPreview = toCellMatrix(previewRange.formulas);
    const headers = (valuesPreview[0] ?? []).map((cell) =>
      cell === null || cell === undefined ? '' : String(cell)
    );

    const attachedRangeAddr =
      scope === 'selection' ? selectedAddress : usedRange.isNullObject ? 'A1' : usedRangeAddress;

    return {
      isMockHost: false,
      workbookName: workbook.name || 'Active Workbook',
      activeSheetName,
      sheetNames,
      selectedAddress,
      usedRangeAddress: usedRange.isNullObject ? '' : usedRangeAddress,
      scope,
      attachedAddress: `${activeSheetName}!${attachedRangeAddr}`,
      headers,
      rowCount: fullRows,
      columnCount: fullCols,
      truncated,
      valuesPreview,
      formulasPreview,
    };
  });
}

export async function hydrateProposalDiffs(actions: ExcelAction[]): Promise<ExcelAction[]> {
  const updateActions = actions.filter(
    (a): a is UpdateCellsAction => a.type === 'UPDATE_CELLS'
  );
  if (updateActions.length === 0) return actions;

  if (!isExcelHostAvailable()) {
    return actions.map((action) => {
      if (action.type !== 'UPDATE_CELLS') return action;
      const { sheetName, rangeAddress } = splitSheetAndRange(action.targetRange);
      const sheet = mockWorkbookState.sheets[sheetName ?? action.sheetName ?? mockWorkbookState.activeSheet];
      const bounds = parseA1Bounds(rangeAddress);
      if (!sheet || !bounds) return action;

      const beforeValues: CellValue[][] = [];
      for (let r = bounds.startRow - 1; r <= bounds.endRow - 1; r++) {
        const row: CellValue[] = [];
        for (let c = bounds.startCol; c <= bounds.endCol; c++) {
          row.push(sheet[r]?.[c] ?? null);
        }
        beforeValues.push(row);
      }
      return {
        ...action,
        beforeValues,
        beforeFormulas: beforeValues,
      };
    });
  }

  return Excel.run(async (context) => {
    const activeSheet = context.workbook.worksheets.getActiveWorksheet();
    activeSheet.load('name');
    const sheets = context.workbook.worksheets;
    sheets.load('items/name');
    await context.sync();

    const existingNames = new Set(sheets.items.map((s) => s.name.toLowerCase()));

    const loadedEntries: Array<{
      action: UpdateCellsAction;
      range: Excel.Range;
    }> = [];

    for (const action of updateActions) {
      const parsed = splitSheetAndRange(action.targetRange);
      const targetSheetName = parsed.sheetName ?? action.sheetName ?? activeSheet.name;
      if (!existingNames.has(targetSheetName.toLowerCase())) {
        continue;
      }

      const sheet = sheets.getItem(targetSheetName);
      const rowCount = Math.max(action.values.length, 1);
      const colCount = Math.max(action.values[0]?.length ?? 1, 1);
      const baseRange = sheet.getRange(parsed.rangeAddress);
      const sizedRange = baseRange.getCell(0, 0).getResizedRange(rowCount - 1, colCount - 1);
      sizedRange.load(['values', 'formulas']);
      loadedEntries.push({ action, range: sizedRange });
    }

    await context.sync();

    const hydratedMap = new Map<UpdateCellsAction, UpdateCellsAction>();
    for (const entry of loadedEntries) {
      hydratedMap.set(entry.action, {
        ...entry.action,
        beforeValues: toCellMatrix(entry.range.values),
        beforeFormulas: toCellMatrix(entry.range.formulas),
      });
    }

    return actions.map((action) =>
      action.type === 'UPDATE_CELLS' ? (hydratedMap.get(action) ?? action) : action
    );
  });
}

function mapChartType(chartType: SupportedChartType): Excel.ChartType {
  switch (chartType) {
    case 'BarClustered':
      return Excel.ChartType.barClustered;
    case 'Line':
      return Excel.ChartType.line;
    case 'Pie':
      return Excel.ChartType.pie;
    case 'Area':
      return Excel.ChartType.area;
    case 'ColumnClustered':
    default:
      return Excel.ChartType.columnClustered;
  }
}

async function applyCreateSheet(
  context: Excel.RequestContext,
  action: CreateSheetAction,
  existingSheetNames: Set<string>,
  createdSheetsTracker: string[]
): Promise<void> {
  const exists = existingSheetNames.has(action.sheetName.toLowerCase());
  const sheet = exists
    ? context.workbook.worksheets.getItem(action.sheetName)
    : context.workbook.worksheets.add(action.sheetName);

  if (!exists) {
    existingSheetNames.add(action.sheetName.toLowerCase());
    createdSheetsTracker.push(action.sheetName);
  }

  const allRows: CellValue[][] = [];
  if (action.headers && action.headers.length > 0) {
    allRows.push(action.headers);
  }
  if (action.rows && action.rows.length > 0) {
    allRows.push(...action.rows);
  }

  if (allRows.length > 0) {
    const colCount = Math.max(...allRows.map((r) => r.length), 1);
    const normalized = normalizeMatrixToShape(allRows, allRows.length, colCount);
    const target = sheet.getCell(0, 0).getResizedRange(allRows.length - 1, colCount - 1);
    target.values = normalized as (string | number | boolean)[][];

    if (action.headers && action.headers.length > 0) {
      const headerRange = sheet.getCell(0, 0).getResizedRange(0, colCount - 1);
      headerRange.format.font.bold = true;
    }
    target.format.autofitColumns();
  }

  if (action.activate !== false) {
    sheet.activate();
  }
}

function applyUpdateCells(
  context: Excel.RequestContext,
  action: UpdateCellsAction
): void {
  const parsed = splitSheetAndRange(action.targetRange);
  const sheet = resolveSheet(context, parsed.sheetName ?? action.sheetName);
  const rowCount = Math.max(action.values.length, 1);
  const colCount = Math.max(...action.values.map((r) => r.length), 1);
  const target = sheet
    .getRange(parsed.rangeAddress)
    .getCell(0, 0)
    .getResizedRange(rowCount - 1, colCount - 1);

  const normalized = normalizeMatrixToShape(action.values, rowCount, colCount);
  target.values = normalized as (string | number | boolean)[][];
}

async function applyFormatRange(
  context: Excel.RequestContext,
  action: FormatRangeAction
): Promise<void> {
  const parsed = splitSheetAndRange(action.targetRange);
  const sheet = resolveSheet(context, parsed.sheetName ?? action.sheetName);
  const range = sheet.getRange(parsed.rangeAddress);
  const fmt = action.format;

  if (fmt.numberFormat !== undefined) {
    range.load(['rowCount', 'columnCount']);
    await context.sync();
    const numFormats = Array.from({ length: range.rowCount }, () =>
      Array.from({ length: range.columnCount }, () => fmt.numberFormat!)
    );
    range.numberFormat = numFormats;
  }

  if (fmt.bold !== undefined) range.format.font.bold = fmt.bold;
  if (fmt.italic !== undefined) range.format.font.italic = fmt.italic;
  if (fmt.fontColor) range.format.font.color = fmt.fontColor;
  if (fmt.fillColor) range.format.fill.color = fmt.fillColor;

  if (fmt.horizontalAlignment) {
    const map: Record<'Left' | 'Center' | 'Right', Excel.HorizontalAlignment> = {
      Left: Excel.HorizontalAlignment.left,
      Center: Excel.HorizontalAlignment.center,
      Right: Excel.HorizontalAlignment.right,
    };
    range.format.horizontalAlignment = map[fmt.horizontalAlignment];
  }

  if (fmt.borders) {
    const borderIndices: Excel.BorderIndex[] = [
      Excel.BorderIndex.edgeTop,
      Excel.BorderIndex.edgeBottom,
      Excel.BorderIndex.edgeLeft,
      Excel.BorderIndex.edgeRight,
      Excel.BorderIndex.insideHorizontal,
      Excel.BorderIndex.insideVertical,
    ];
    for (const idx of borderIndices) {
      const border = range.format.borders.getItem(idx);
      border.style = Excel.BorderLineStyle.continuous;
      border.color = '#CBD5E1';
    }
  }

  if (fmt.autoFitColumns) range.format.autofitColumns();
  if (fmt.autoFitRows) range.format.autofitRows();
}

function applyAddChart(
  context: Excel.RequestContext,
  action: AddChartAction
): void {
  const parsedData = splitSheetAndRange(action.dataRange);
  const sheet = resolveSheet(context, parsedData.sheetName ?? action.sheetName);
  const dataRange = sheet.getRange(parsedData.rangeAddress);

  const seriesByMap: Record<'Auto' | 'Columns' | 'Rows', Excel.ChartSeriesBy> = {
    Auto: Excel.ChartSeriesBy.auto,
    Columns: Excel.ChartSeriesBy.columns,
    Rows: Excel.ChartSeriesBy.rows,
  };

  const chart = sheet.charts.add(
    mapChartType(action.chartType),
    dataRange,
    seriesByMap[action.seriesBy ?? 'Auto']
  );

  if (action.title) {
    chart.title.text = action.title;
  }

  if (action.positionRange) {
    const parsedPos = splitSheetAndRange(action.positionRange);
    const bounds = parseA1Bounds(parsedPos.rangeAddress);
    if (bounds) {
      const posRange = sheet.getRange(parsedPos.rangeAddress);
      const topLeft = posRange.getCell(0, 0);
      const bottomRight = posRange.getCell(
        Math.max(bounds.endRow - bounds.startRow, 10),
        Math.max(bounds.endCol - bounds.startCol, 5)
      );
      chart.setPosition(topLeft, bottomRight);
    }
  }
}

function applySortFilter(
  context: Excel.RequestContext,
  action: SortFilterAction
): void {
  const parsed = splitSheetAndRange(action.targetRange);
  const sheet = resolveSheet(context, parsed.sheetName ?? action.sheetName);
  const range = sheet.getRange(parsed.rangeAddress);

  if (action.sortBy && action.sortBy.length > 0) {
    const fields: Excel.SortField[] = action.sortBy.map((s) => ({
      key: s.columnIndex,
      ascending: s.ascending,
    }));
    range.sort.apply(fields, false, true);
  }

  if (action.filterCriteria) {
    if (action.filterCriteria.values && action.filterCriteria.values.length > 0) {
      sheet.autoFilter.apply(range, action.filterCriteria.columnIndex, {
        filterOn: Excel.FilterOn.values,
        values: action.filterCriteria.values,
      });
    } else if (action.filterCriteria.criterion1) {
      sheet.autoFilter.apply(range, action.filterCriteria.columnIndex, {
        filterOn: Excel.FilterOn.custom,
        criterion1: action.filterCriteria.criterion1,
      });
    } else {
      sheet.autoFilter.apply(range);
    }
  } else if (action.applyAutoFilter) {
    sheet.autoFilter.apply(range);
  }
}

export async function applyProposal(
  actions: ExcelAction[],
  description: string
): Promise<UndoSnapshot> {
  if (!isExcelHostAvailable()) {
    const ranges: RangeSnapshot[] = [];
    const createdSheets: string[] = [];

    for (const action of actions) {
      if (action.type === 'CREATE_SHEET') {
        if (!mockWorkbookState.sheets[action.sheetName]) {
          createdSheets.push(action.sheetName);
        }
        const rows: CellValue[][] = [];
        if (action.headers) rows.push(action.headers);
        if (action.rows) rows.push(...action.rows);
        mockWorkbookState.sheets[action.sheetName] = rows;
        if (action.activate !== false) {
          mockWorkbookState.activeSheet = action.sheetName;
        }
      } else if (action.type === 'UPDATE_CELLS') {
        const parsed = splitSheetAndRange(action.targetRange);
        const targetSheetName = parsed.sheetName ?? action.sheetName ?? mockWorkbookState.activeSheet;
        const sheet = mockWorkbookState.sheets[targetSheetName] ?? [];
        const bounds = parseA1Bounds(parsed.rangeAddress);
        if (bounds) {
          const prevValues: CellValue[][] = [];
          for (let r = 0; r < action.values.length; r++) {
            const rowIdx = bounds.startRow - 1 + r;
            while (sheet.length <= rowIdx) sheet.push([]);
            const prevRow: CellValue[] = [];
            for (let c = 0; c < (action.values[r]?.length ?? 0); c++) {
              const colIdx = bounds.startCol + c;
              prevRow.push(sheet[rowIdx][colIdx] ?? null);
              sheet[rowIdx][colIdx] = action.values[r][c] ?? null;
            }
            prevValues.push(prevRow);
          }
          ranges.push({
            sheetName: targetSheetName,
            address: parsed.rangeAddress,
            values: prevValues,
            formulas: prevValues,
          });
        }
      }
    }

    return {
      id: `undo-${Date.now()}`,
      timestamp: Date.now(),
      description,
      createdSheets,
      ranges,
    };
  }

  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    const activeSheet = sheets.getActiveWorksheet();
    sheets.load('items/name');
    activeSheet.load('name');
    await context.sync();

    const existingNames = new Set(sheets.items.map((s) => s.name.toLowerCase()));
    const snapshotRefs: Array<{
      sheetName: string;
      address: string;
      range: Excel.Range;
    }> = [];

    for (const action of actions) {
      if (action.type !== 'UPDATE_CELLS') continue;
      const parsed = splitSheetAndRange(action.targetRange);
      const sheetName = parsed.sheetName ?? action.sheetName ?? activeSheet.name;
      if (!existingNames.has(sheetName.toLowerCase())) continue;

      const sheet = sheets.getItem(sheetName);
      const rowCount = Math.max(action.values.length, 1);
      const colCount = Math.max(...action.values.map((r) => r.length), 1);
      const range = sheet
        .getRange(parsed.rangeAddress)
        .getCell(0, 0)
        .getResizedRange(rowCount - 1, colCount - 1);
      range.load(['address', 'values', 'formulas']);
      snapshotRefs.push({
        sheetName,
        address: parsed.rangeAddress,
        range,
      });
    }

    await context.sync();

    const rangeSnapshots: RangeSnapshot[] = snapshotRefs.map((ref) => ({
      sheetName: ref.sheetName,
      address: splitSheetAndRange(ref.range.address).rangeAddress,
      values: toCellMatrix(ref.range.values),
      formulas: toCellMatrix(ref.range.formulas),
    }));

    const createdSheets: string[] = [];

    for (const action of actions) {
      switch (action.type) {
        case 'CREATE_SHEET':
          await applyCreateSheet(context, action, existingNames, createdSheets);
          break;
        case 'UPDATE_CELLS':
          applyUpdateCells(context, action);
          break;
        case 'FORMAT_RANGE':
          await applyFormatRange(context, action);
          break;
        case 'ADD_CHART':
          applyAddChart(context, action);
          break;
        case 'SORT_FILTER':
          applySortFilter(context, action);
          break;
      }
    }

    await context.sync();

    return {
      id: `undo-${Date.now()}`,
      timestamp: Date.now(),
      description,
      createdSheets,
      ranges: rangeSnapshots,
    };
  });
}

export async function revertLastChange(snapshot: UndoSnapshot): Promise<void> {
  if (!isExcelHostAvailable()) {
    for (const sheetName of snapshot.createdSheets) {
      delete mockWorkbookState.sheets[sheetName];
      if (mockWorkbookState.activeSheet === sheetName) {
        mockWorkbookState.activeSheet = Object.keys(mockWorkbookState.sheets)[0] ?? 'Sales';
      }
    }
    for (const snap of [...snapshot.ranges].reverse()) {
      const sheet = mockWorkbookState.sheets[snap.sheetName];
      const bounds = parseA1Bounds(snap.address);
      if (!sheet || !bounds) continue;
      const restored = mergeRestoreMatrix(snap.values, snap.formulas);
      for (let r = 0; r < restored.length; r++) {
        for (let c = 0; c < restored[r].length; c++) {
          if (sheet[bounds.startRow - 1 + r]) {
            sheet[bounds.startRow - 1 + r][bounds.startCol + c] = restored[r][c];
          }
        }
      }
    }
    return;
  }

  await Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load('items/name');
    await context.sync();

    const existingNames = new Set(sheets.items.map((s) => s.name.toLowerCase()));

    for (const snap of [...snapshot.ranges].reverse()) {
      if (!existingNames.has(snap.sheetName.toLowerCase())) continue;
      const sheet = sheets.getItem(snap.sheetName);
      const restoreValues = mergeRestoreMatrix(snap.values, snap.formulas);
      const rowCount = Math.max(restoreValues.length, 1);
      const colCount = Math.max(...restoreValues.map((r) => r.length), 1);
      const range = sheet
        .getRange(snap.address)
        .getCell(0, 0)
        .getResizedRange(rowCount - 1, colCount - 1);
      range.values = restoreValues as (string | number | boolean)[][];
    }

    if (snapshot.createdSheets.length > 0 && sheets.items.length > snapshot.createdSheets.length) {
      for (const createdName of snapshot.createdSheets) {
        if (existingNames.has(createdName.toLowerCase())) {
          sheets.getItem(createdName).delete();
        }
      }
    }

    await context.sync();
  });
}

export function subscribeSelectionChanges(onChange: () => void): () => void {
  if (!isExcelHostAvailable()) {
    return () => undefined;
  }

  let disposed = false;
  let selectionHandler: OfficeExtension.EventHandlerResult<Excel.SelectionChangedEventArgs> | null =
    null;
  let activatedHandler: OfficeExtension.EventHandlerResult<Excel.WorksheetActivatedEventArgs> | null =
    null;

  Excel.run(async (context) => {
    if (disposed) return;
    selectionHandler = context.workbook.onSelectionChanged.add(async () => {
      onChange();
    });
    activatedHandler = context.workbook.worksheets.onActivated.add(async () => {
      onChange();
    });
    await context.sync();
  }).catch(() => {
    // Ignore event hook errors on unsupported host versions
  });

  return () => {
    disposed = true;
    if (!selectionHandler && !activatedHandler) return;
    Excel.run(async (context) => {
      selectionHandler?.remove();
      activatedHandler?.remove();
      await context.sync();
    }).catch(() => {
      // Ignore cleanup errors
    });
  };
}
