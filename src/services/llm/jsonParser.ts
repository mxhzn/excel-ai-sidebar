import type { CellValue } from '../../types/excel';
import type {
  AddChartAction,
  CreateSheetAction,
  ExcelAction,
  FormatRangeAction,
  ProposalPlan,
  SortFilterAction,
  SupportedChartType,
  UpdateCellsAction,
} from '../../types/proposal';

const VALID_CHART_TYPES: SupportedChartType[] = [
  'ColumnClustered',
  'BarClustered',
  'Line',
  'Pie',
  'Area',
];

function stripCodeFences(raw: string): string {
  const trimmed = raw.trim();
  const fencedBlock = trimmed.match(/```(?:json)?\s*\r?\n?([\s\S]*?)\r?\n?```/i);
  if (fencedBlock) {
    return fencedBlock[1].trim();
  }
  return trimmed.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '').trim();
}

function extractFirstJsonObject(raw: string): string {
  const cleaned = stripCodeFences(raw);
  if (cleaned.startsWith('{') && cleaned.endsWith('}')) {
    return cleaned;
  }

  // Scan for the first balanced JSON object, respecting string literals & escapes
  const start = cleaned.indexOf('{');
  if (start === -1) return cleaned;

  let depth = 0;
  let inString = false;
  let escaped = false;

  for (let i = start; i < cleaned.length; i++) {
    const ch = cleaned[i];
    if (escaped) {
      escaped = false;
      continue;
    }
    if (ch === '\\' && inString) {
      escaped = true;
      continue;
    }
    if (ch === '"') {
      inString = !inString;
      continue;
    }
    if (!inString) {
      if (ch === '{') depth++;
      else if (ch === '}') {
        depth--;
        if (depth === 0) {
          return cleaned.slice(start, i + 1);
        }
      }
    }
  }

  const end = cleaned.lastIndexOf('}');
  if (end > start) {
    return cleaned.slice(start, end + 1);
  }
  return cleaned;
}

function normalizeCellValue(val: unknown): CellValue {
  if (
    val === null ||
    typeof val === 'string' ||
    typeof val === 'number' ||
    typeof val === 'boolean'
  ) {
    return val;
  }
  if (val === undefined) return null;
  return String(val);
}

function normalizeMatrix(raw: unknown): CellValue[][] {
  if (!Array.isArray(raw)) {
    throw new Error('UPDATE_CELLS.values must be a 2D array.');
  }
  return raw.map((row) =>
    Array.isArray(row) ? row.map(normalizeCellValue) : [normalizeCellValue(row)]
  );
}

function validateAction(raw: unknown, index: number): ExcelAction {
  if (!raw || typeof raw !== 'object') {
    throw new Error(`Action #${index + 1} is not an object.`);
  }
  const obj = raw as Record<string, unknown>;
  const type = obj.type;
  const description =
    typeof obj.description === 'string' && obj.description.trim()
      ? obj.description.trim()
      : `${String(type)} action`;
  const sheetName =
    typeof obj.sheetName === 'string' && obj.sheetName.trim()
      ? obj.sheetName.trim()
      : undefined;

  switch (type) {
    case 'UPDATE_CELLS': {
      if (typeof obj.targetRange !== 'string' || !obj.targetRange.trim()) {
        throw new Error(`Action #${index + 1} (UPDATE_CELLS) is missing targetRange.`);
      }
      const action: UpdateCellsAction = {
        type: 'UPDATE_CELLS',
        sheetName,
        targetRange: obj.targetRange.trim(),
        description,
        values: normalizeMatrix(obj.values),
      };
      return action;
    }

    case 'FORMAT_RANGE': {
      if (typeof obj.targetRange !== 'string' || !obj.targetRange.trim()) {
        throw new Error(`Action #${index + 1} (FORMAT_RANGE) is missing targetRange.`);
      }
      const rawFmt = (obj.format && typeof obj.format === 'object' ? obj.format : {}) as Record<
        string,
        unknown
      >;
      const alignment = rawFmt.horizontalAlignment;
      const validAlignment =
        alignment === 'Left' || alignment === 'Center' || alignment === 'Right'
          ? alignment
          : undefined;

      const action: FormatRangeAction = {
        type: 'FORMAT_RANGE',
        sheetName,
        targetRange: obj.targetRange.trim(),
        description,
        format: {
          bold: typeof rawFmt.bold === 'boolean' ? rawFmt.bold : undefined,
          italic: typeof rawFmt.italic === 'boolean' ? rawFmt.italic : undefined,
          fontColor: typeof rawFmt.fontColor === 'string' ? rawFmt.fontColor : undefined,
          fillColor: typeof rawFmt.fillColor === 'string' ? rawFmt.fillColor : undefined,
          numberFormat:
            typeof rawFmt.numberFormat === 'string' ? rawFmt.numberFormat : undefined,
          horizontalAlignment: validAlignment,
          autoFitColumns:
            typeof rawFmt.autoFitColumns === 'boolean' ? rawFmt.autoFitColumns : undefined,
          autoFitRows:
            typeof rawFmt.autoFitRows === 'boolean' ? rawFmt.autoFitRows : undefined,
          borders: typeof rawFmt.borders === 'boolean' ? rawFmt.borders : undefined,
        },
      };
      return action;
    }

    case 'CREATE_SHEET': {
      const name =
        typeof obj.sheetName === 'string' && obj.sheetName.trim()
          ? obj.sheetName.trim()
          : `Sheet_${index + 1}`;
      const action: CreateSheetAction = {
        type: 'CREATE_SHEET',
        sheetName: name,
        activate: typeof obj.activate === 'boolean' ? obj.activate : true,
        description,
        headers: Array.isArray(obj.headers) ? obj.headers.map((h) => String(h)) : undefined,
        rows: Array.isArray(obj.rows) ? normalizeMatrix(obj.rows) : undefined,
      };
      return action;
    }

    case 'ADD_CHART': {
      if (typeof obj.dataRange !== 'string' || !obj.dataRange.trim()) {
        throw new Error(`Action #${index + 1} (ADD_CHART) is missing dataRange.`);
      }
      const chartType = VALID_CHART_TYPES.includes(obj.chartType as SupportedChartType)
        ? (obj.chartType as SupportedChartType)
        : 'ColumnClustered';
      const seriesBy =
        obj.seriesBy === 'Columns' || obj.seriesBy === 'Rows' || obj.seriesBy === 'Auto'
          ? obj.seriesBy
          : 'Auto';

      const action: AddChartAction = {
        type: 'ADD_CHART',
        sheetName,
        chartType,
        dataRange: obj.dataRange.trim(),
        title: typeof obj.title === 'string' ? obj.title : undefined,
        positionRange:
          typeof obj.positionRange === 'string' && obj.positionRange.trim()
            ? obj.positionRange.trim()
            : undefined,
        seriesBy,
        description,
      };
      return action;
    }

    case 'SORT_FILTER': {
      if (typeof obj.targetRange !== 'string' || !obj.targetRange.trim()) {
        throw new Error(`Action #${index + 1} (SORT_FILTER) is missing targetRange.`);
      }
      const sortBy = Array.isArray(obj.sortBy)
        ? obj.sortBy
            .filter((s): s is Record<string, unknown> => Boolean(s && typeof s === 'object'))
            .map((s) => ({
              columnIndex: typeof s.columnIndex === 'number' ? Math.max(0, s.columnIndex) : 0,
              ascending: typeof s.ascending === 'boolean' ? s.ascending : true,
            }))
        : undefined;

      const rawFilter =
        obj.filterCriteria && typeof obj.filterCriteria === 'object'
          ? (obj.filterCriteria as Record<string, unknown>)
          : undefined;

      const action: SortFilterAction = {
        type: 'SORT_FILTER',
        sheetName,
        targetRange: obj.targetRange.trim(),
        description,
        sortBy,
        applyAutoFilter:
          typeof obj.applyAutoFilter === 'boolean' ? obj.applyAutoFilter : undefined,
        filterCriteria: rawFilter
          ? {
              columnIndex:
                typeof rawFilter.columnIndex === 'number'
                  ? Math.max(0, rawFilter.columnIndex)
                  : 0,
              values: Array.isArray(rawFilter.values)
                ? rawFilter.values.map((v) => String(v))
                : undefined,
              criterion1:
                typeof rawFilter.criterion1 === 'string' ? rawFilter.criterion1 : undefined,
            }
          : undefined,
      };
      return action;
    }

    default:
      throw new Error(`Unsupported action type "${String(type)}" at index ${index}.`);
  }
}

export function parseProposalJson(rawText: string): ProposalPlan {
  const jsonCandidate = extractFirstJsonObject(rawText);
  let parsed: unknown;

  try {
    parsed = JSON.parse(jsonCandidate);
  } catch (error) {
    throw new Error(
      `Model returned invalid JSON (${error instanceof Error ? error.message : 'parse error'}).`
    );
  }

  if (!parsed || typeof parsed !== 'object') {
    throw new Error('Model response must be a JSON object.');
  }

  const obj = parsed as Record<string, unknown>;
  const explanation =
    typeof obj.explanation === 'string' && obj.explanation.trim()
      ? obj.explanation.trim()
      : 'Review the proposed workbook changes below.';

  const summary =
    typeof obj.summary === 'string' && obj.summary.trim() ? obj.summary.trim() : undefined;

  const rawActions = Array.isArray(obj.actions) ? obj.actions : [];
  const actions = rawActions.map((item, idx) => validateAction(item, idx));

  return {
    explanation,
    summary,
    actions,
  };
}
