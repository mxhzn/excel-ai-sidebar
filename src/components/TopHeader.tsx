import { useId, useState } from 'react';
import {
  AlertTriangle,
  RefreshCw,
  RotateCcw,
  Settings,
  Sparkles,
  Table2,
} from 'lucide-react';
import type { ContextScope, UndoSnapshot, WorkbookContext } from '../types/excel';
import {
  PROVIDER_CATALOG,
  PROVIDER_ORDER,
  type ProviderId,
} from '../types/llm';

interface TopHeaderProps {
  activeProvider: ProviderId;
  activeModel: string;
  availableModels: string[];
  modelsLoading: boolean;
  hasKeyForProvider: boolean;
  context: WorkbookContext | null;
  contextScope: ContextScope;
  contextLoading: boolean;
  lastUndo: UndoSnapshot | null;
  reverting: boolean;
  onChangeProvider: (provider: ProviderId) => void;
  onChangeModel: (model: string) => void;
  onRefreshContext: () => void;
  onRevertLast: () => void;
  onOpenSettings: () => void;
}

const CUSTOM_SENTINEL = '__custom__';

export function TopHeader({
  activeProvider,
  activeModel,
  availableModels,
  modelsLoading,
  hasKeyForProvider,
  context,
  contextScope,
  contextLoading,
  lastUndo,
  reverting,
  onChangeProvider,
  onChangeModel,
  onRefreshContext,
  onRevertLast,
  onOpenSettings,
}: TopHeaderProps) {
  const providerSelectId = useId();
  const modelSelectId = useId();
  const customModelInputId = useId();

  const modelChoices =
    availableModels.length > 0 ? availableModels : PROVIDER_CATALOG[activeProvider].models;
  const isListed = modelChoices.includes(activeModel);
  const [customInputOpen, setCustomInputOpen] = useState(false);

  const showCustomInput = customInputOpen || (!modelsLoading && !isListed);
  const selectValue = showCustomInput ? CUSTOM_SENTINEL : activeModel;

  const contextBadgeText = context
    ? context.scope === 'selection'
      ? context.attachedAddress
      : `${context.activeSheetName} (Entire Sheet)`
    : contextScope === 'selection'
      ? 'Selection'
      : 'Entire Active Sheet';

  return (
    <header className="shrink-0 border-b border-slate-200 bg-white px-3 py-2.5 shadow-2xs">
      <div className="flex items-center justify-between gap-2">
        <div className="flex min-w-0 items-center gap-1.5">
          <div className="flex h-6 w-6 shrink-0 items-center justify-center rounded-md bg-emerald-600 text-white">
            <Sparkles className="h-3.5 w-3.5" aria-hidden="true" />
          </div>
          <span className="truncate text-xs font-semibold text-slate-900">
            AI Helper
          </span>
          {context?.isMockHost && (
            <span className="rounded bg-amber-100 px-1.5 py-0.5 text-[10px] font-medium text-amber-800">
              Demo
            </span>
          )}
        </div>

        <div className="flex items-center gap-1">
          {lastUndo && (
            <button
              type="button"
              onClick={onRevertLast}
              disabled={reverting}
              className="inline-flex min-h-[28px] items-center gap-1 rounded-md border border-amber-300 bg-amber-50 px-2 py-1 text-[11px] font-medium text-amber-900 hover:bg-amber-100 disabled:opacity-60"
            >
              <RotateCcw className="h-3 w-3" aria-hidden="true" />
              <span>{reverting ? 'Reverting...' : 'Revert Last Change'}</span>
            </button>
          )}
          <button
            type="button"
            onClick={onOpenSettings}
            aria-label="Open API and provider settings"
            className="flex h-8 w-8 items-center justify-center rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-100 hover:text-slate-900"
          >
            <Settings className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>
      </div>

      {/* Provider + Model Switcher */}
      <div className="mt-2 grid grid-cols-2 gap-1.5">
        <div className="flex flex-col gap-0.5">
          <label htmlFor={providerSelectId} className="visually-hidden">
            AI Provider
          </label>
          <select
            id={providerSelectId}
            value={activeProvider}
            onChange={(e) => {
              const nextProvider = e.target.value as ProviderId;
              setCustomInputOpen(false);
              onChangeProvider(nextProvider);
            }}
            className="min-h-[32px] w-full rounded-md border border-slate-300 bg-slate-50 px-2 py-1 text-xs font-medium text-slate-800"
          >
            {PROVIDER_ORDER.map((id) => (
              <option key={id} value={id}>
                {PROVIDER_CATALOG[id].shortLabel}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-col gap-0.5">
          <label htmlFor={modelSelectId} className="visually-hidden">
            Model
          </label>
          <select
            id={modelSelectId}
            value={selectValue}
            onChange={(e) => {
              const val = e.target.value;
              if (val === CUSTOM_SENTINEL) {
                setCustomInputOpen(true);
              } else {
                setCustomInputOpen(false);
                onChangeModel(val);
              }
            }}
            className="min-h-[32px] w-full rounded-md border border-slate-300 bg-slate-50 px-2 py-1 text-xs font-medium text-slate-800"
          >
            {modelChoices.map((modelId) => (
              <option key={modelId} value={modelId}>
                {modelId}
              </option>
            ))}
            <option value={CUSTOM_SENTINEL}>Other (enter ID)...</option>
          </select>
        </div>
      </div>

      {showCustomInput && (
        <div className="mt-1.5 flex items-center gap-1.5">
          <label htmlFor={customModelInputId} className="visually-hidden">
            Custom Model ID
          </label>
          <input
            id={customModelInputId}
            type="text"
            value={activeModel}
            onChange={(e) => onChangeModel(e.target.value)}
            placeholder={`Enter custom ${PROVIDER_CATALOG[activeProvider].shortLabel} model ID`}
            autoCorrect="off"
            autoCapitalize="none"
            spellCheck={false}
            className="min-h-[30px] w-full rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs text-slate-900 placeholder:text-slate-400"
          />
        </div>
      )}

      {/* Context Indicator Badge + Missing Key Notice */}
      <div className="mt-2 flex items-center justify-between gap-2">
        <div className="inline-flex min-w-0 items-center gap-1.5 rounded-full border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-[11px] font-medium text-emerald-900">
          <Table2 className="h-3 w-3 shrink-0 text-emerald-700" aria-hidden="true" />
          <span className="truncate">{contextBadgeText}</span>
          {context?.truncated && (
            <span className="shrink-0 text-[10px] text-emerald-700">(preview)</span>
          )}
        </div>

        <button
          type="button"
          onClick={onRefreshContext}
          disabled={contextLoading}
          aria-label="Refresh Excel context"
          className="flex h-7 w-7 shrink-0 items-center justify-center rounded-md text-slate-500 hover:bg-slate-100 hover:text-slate-800 disabled:opacity-50"
        >
          <RefreshCw
            className={`h-3.5 w-3.5 ${contextLoading ? 'animate-spin' : ''}`}
            aria-hidden="true"
          />
        </button>
      </div>

      {PROVIDER_CATALOG[activeProvider].requiresApiKey && !hasKeyForProvider && (
        <div className="mt-2 flex items-center justify-between gap-2 rounded-md border border-amber-200 bg-amber-50 px-2.5 py-1.5 text-[11px] text-amber-900">
          <span className="flex items-center gap-1.5">
            <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-amber-600" aria-hidden="true" />
            <span>No {PROVIDER_CATALOG[activeProvider].shortLabel} API key set.</span>
          </span>
          <button
            type="button"
            onClick={onOpenSettings}
            className="shrink-0 font-semibold text-amber-900 underline hover:text-amber-700"
          >
            Add key
          </button>
        </div>
      )}
    </header>
  );
}
