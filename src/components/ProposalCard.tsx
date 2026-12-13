import { useState } from 'react';
import {
  ArrowDownUp,
  BarChart3,
  Check,
  CheckCircle2,
  FilePlus2,
  Paintbrush,
  RotateCcw,
  TableProperties,
  X,
  XCircle,
} from 'lucide-react';
import { formatCellForDisplay, getCellAddressAt } from '../services/excel/rangeUtils';
import type {
  ActionType,
  ExcelAction,
  FormatRangeAction,
  ProposalPlan,
  ProposalStatus,
  UpdateCellsAction,
} from '../types/proposal';

export interface ProposalMessageItem {
  id: string;
  plan: ProposalPlan;
  status: ProposalStatus;
  errorMessage?: string;
}

interface ProposalCardProps {
  item: ProposalMessageItem;
  onApprove: (id: string) => void;
  onReject: (id: string) => void;
}

const ACTION_BADGE_MAP: Record<
  ActionType,
  { label: string; badgeClass: string; Icon: typeof TableProperties }
> = {
  UPDATE_CELLS: {
    label: 'Update Cells',
    badgeClass: 'bg-blue-50 text-blue-800 border-blue-200',
    Icon: TableProperties,
  },
  FORMAT_RANGE: {
    label: 'Format',
    badgeClass: 'bg-violet-50 text-violet-800 border-violet-200',
    Icon: Paintbrush,
  },
  CREATE_SHEET: {
    label: 'New Sheet',
    badgeClass: 'bg-teal-50 text-teal-800 border-teal-200',
    Icon: FilePlus2,
  },
  ADD_CHART: {
    label: 'Add Chart',
    badgeClass: 'bg-indigo-50 text-indigo-800 border-indigo-200',
    Icon: BarChart3,
  },
  SORT_FILTER: {
    label: 'Sort / Filter',
    badgeClass: 'bg-amber-50 text-amber-800 border-amber-200',
    Icon: ArrowDownUp,
  },
};

function describeFormatRules(action: FormatRangeAction): string[] {
  const f = action.format;
  const rules: string[] = [];
  if (f.bold !== undefined) rules.push(f.bold ? 'Bold text' : 'Remove bold');
  if (f.italic !== undefined) rules.push(f.italic ? 'Italic text' : 'Remove italic');
  if (f.fontColor) rules.push(`Font color ${f.fontColor}`);
  if (f.fillColor) rules.push(`Fill color ${f.fillColor}`);
  if (f.numberFormat) rules.push(`Number format "${f.numberFormat}"`);
  if (f.horizontalAlignment) rules.push(`Align ${f.horizontalAlignment.toLowerCase()}`);
  if (f.borders) rules.push('Add cell borders');
  if (f.autoFitColumns) rules.push('Auto-fit column widths');
  if (f.autoFitRows) rules.push('Auto-fit row heights');
  return rules.length > 0 ? rules : ['Apply range formatting'];
}

interface CellDiffEntry {
  cell: string;
  before: string;
  after: string;
}

function buildCellDiffs(action: UpdateCellsAction): CellDiffEntry[] {
  const entries: CellDiffEntry[] = [];
  for (let r = 0; r < action.values.length; r++) {
    const row = action.values[r] ?? [];
    for (let c = 0; c < row.length; c++) {
      const beforeFormula = action.beforeFormulas?.[r]?.[c];
      const beforeVal = action.beforeValues?.[r]?.[c];
      const rawBefore =
        typeof beforeFormula === 'string' && beforeFormula.startsWith('=')
          ? beforeFormula
          : beforeVal;
      entries.push({
        cell: getCellAddressAt(action.targetRange, r, c),
        before: formatCellForDisplay(rawBefore),
        after: formatCellForDisplay(row[c]),
      });
    }
  }
  return entries;
}

function UpdateCellsDiff({ action }: { action: UpdateCellsAction }) {
  const [expanded, setExpanded] = useState(false);
  const diffs = buildCellDiffs(action);
  const previewLimit = 10;
  const visibleDiffs = expanded ? diffs : diffs.slice(0, previewLimit);
  const remaining = diffs.length - previewLimit;

  return (
    <div className="mt-2 overflow-hidden rounded-md border border-slate-200 bg-white">
      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-left text-[11px]">
          <caption className="visually-hidden">
            Before and after cell values for {action.targetRange}
          </caption>
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
              <th scope="col" className="px-2 py-1 font-semibold">
                Cell
              </th>
              <th scope="col" className="px-2 py-1 font-semibold">
                Before
              </th>
              <th scope="col" className="px-2 py-1 font-semibold">
                After
              </th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {visibleDiffs.map((entry) => (
              <tr key={entry.cell} className="align-top">
                <td className="px-2 py-1 font-mono font-medium text-slate-700">
                  {entry.cell}
                </td>
                <td className="max-w-[95px] truncate px-2 py-1 font-mono text-rose-700/80 line-through">
                  {entry.before}
                </td>
                <td className="max-w-[120px] break-all px-2 py-1 font-mono font-medium text-emerald-800 bg-emerald-50/50">
                  {entry.after}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {remaining > 0 && (
        <button
          type="button"
          onClick={() => setExpanded((prev) => !prev)}
          className="w-full border-t border-slate-200 bg-slate-50 px-2 py-1 text-center text-[11px] font-medium text-slate-700 hover:bg-slate-100"
        >
          {expanded ? 'Show fewer cells' : `Show ${remaining} more cell${remaining === 1 ? '' : 's'}`}
        </button>
      )}
    </div>
  );
}

function ActionSummary({ action }: { action: ExcelAction }) {
  const meta = ACTION_BADGE_MAP[action.type];
  const Icon = meta.Icon;

  const targetLabel =
    action.type === 'CREATE_SHEET'
      ? action.sheetName
      : action.type === 'ADD_CHART'
        ? `${action.sheetName ? `${action.sheetName}!` : ''}${action.dataRange}`
        : `${action.sheetName ? `${action.sheetName}!` : ''}${action.targetRange}`;

  return (
    <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5">
      <div className="flex flex-wrap items-center justify-between gap-1.5">
        <span
          className={`inline-flex items-center gap-1 rounded border px-1.5 py-0.5 text-[10px] font-semibold ${meta.badgeClass}`}
        >
          <Icon className="h-3 w-3" aria-hidden="true" />
          {meta.label}
        </span>
        <span className="rounded bg-white px-1.5 py-0.5 font-mono text-[11px] font-semibold text-slate-800 ring-1 ring-slate-200">
          {targetLabel}
        </span>
      </div>

      <p className="mt-1.5 text-xs text-slate-700">{action.description}</p>

      {action.type === 'UPDATE_CELLS' && <UpdateCellsDiff action={action} />}

      {action.type === 'FORMAT_RANGE' && (
        <ul className="mt-1.5 flex flex-wrap gap-1">
          {describeFormatRules(action).map((rule) => (
            <li
              key={rule}
              className="rounded bg-white px-1.5 py-0.5 text-[10px] font-medium text-slate-700 ring-1 ring-slate-200"
            >
              {rule}
            </li>
          ))}
        </ul>
      )}

      {action.type === 'CREATE_SHEET' && (
        <div className="mt-1.5 text-[11px] text-slate-600">
          {action.headers && action.headers.length > 0 && (
            <p className="truncate font-mono">Headers: {action.headers.join(', ')}</p>
          )}
          {action.rows && <p>{action.rows.length} row(s) of data</p>}
        </div>
      )}

      {action.type === 'ADD_CHART' && (
        <div className="mt-1.5 flex flex-wrap gap-1.5 text-[11px] text-slate-600">
          <span className="rounded bg-white px-1.5 py-0.5 ring-1 ring-slate-200">
            Type: {action.chartType}
          </span>
          {action.title && (
            <span className="rounded bg-white px-1.5 py-0.5 ring-1 ring-slate-200">
              Title: {action.title}
            </span>
          )}
          {action.positionRange && (
            <span className="rounded bg-white px-1.5 py-0.5 font-mono ring-1 ring-slate-200">
              At: {action.positionRange}
            </span>
          )}
        </div>
      )}

      {action.type === 'SORT_FILTER' && (
        <div className="mt-1.5 flex flex-wrap gap-1.5 text-[11px] text-slate-600">
          {action.sortBy?.map((s, idx) => (
            <span
              key={`${s.columnIndex}-${idx}`}
              className="rounded bg-white px-1.5 py-0.5 ring-1 ring-slate-200"
            >
              Col {s.columnIndex + 1} ({s.ascending ? 'Asc' : 'Desc'})
            </span>
          ))}
          {action.applyAutoFilter && (
            <span className="rounded bg-white px-1.5 py-0.5 ring-1 ring-slate-200">
              Enable AutoFilter
            </span>
          )}
        </div>
      )}
    </div>
  );
}

export function ProposalCard({ item, onApprove, onReject }: ProposalCardProps) {
  const { plan, status, errorMessage } = item;
  const canAct = status === 'pending' || status === 'error';

  return (
    <section
      aria-label="Proposed workbook changes"
      className="mt-2 rounded-xl border border-slate-200 bg-white p-3 shadow-xs"
    >
      <div className="flex items-center justify-between gap-2 border-b border-slate-100 pb-2">
        <span className="text-xs font-semibold text-slate-900">
          Proposed Changes ({plan.actions.length})
        </span>

        {status === 'applied' && (
          <span className="inline-flex items-center gap-1 rounded-full bg-emerald-100 px-2 py-0.5 text-[11px] font-semibold text-emerald-800">
            <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
            Applied
          </span>
        )}
        {status === 'rejected' && (
          <span className="inline-flex items-center gap-1 rounded-full bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-600">
            <XCircle className="h-3 w-3" aria-hidden="true" />
            Rejected
          </span>
        )}
        {status === 'reverted' && (
          <span className="inline-flex items-center gap-1 rounded-full bg-amber-100 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
            <RotateCcw className="h-3 w-3" aria-hidden="true" />
            Reverted
          </span>
        )}
        {status === 'applying' && (
          <span className="text-[11px] font-medium text-emerald-700">Applying...</span>
        )}
      </div>

      {plan.summary && (
        <p className="mt-2 text-xs font-medium text-slate-700">{plan.summary}</p>
      )}

      <div className="mt-2 flex flex-col gap-2">
        {plan.actions.map((action, index) => (
          <ActionSummary key={`${action.type}-${index}`} action={action} />
        ))}
      </div>

      {errorMessage && (
        <div
          role="alert"
          className="mt-2 rounded-lg border border-rose-200 bg-rose-50 px-2.5 py-2 text-xs text-rose-800"
        >
          {errorMessage}
        </div>
      )}

      {canAct && (
        <div className="mt-3 flex items-center gap-2 border-t border-slate-100 pt-2.5">
          <button
            type="button"
            onClick={() => onApprove(item.id)}
            className="inline-flex min-h-[36px] flex-1 items-center justify-center gap-1.5 rounded-lg bg-emerald-600 px-3 py-1.5 text-xs font-semibold text-white shadow-xs hover:bg-emerald-700"
          >
            <Check className="h-3.5 w-3.5" aria-hidden="true" />
            Approve &amp; Apply
          </button>
          <button
            type="button"
            onClick={() => onReject(item.id)}
            className="inline-flex min-h-[36px] items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
          >
            <X className="h-3.5 w-3.5" aria-hidden="true" />
            Reject / Cancel
          </button>
        </div>
      )}
    </section>
  );
}
