import { useEffect, useId, useRef, useState, type FormEvent } from 'react';
import {
  CheckCircle2,
  Eye,
  EyeOff,
  ShieldCheck,
  Trash2,
  X,
  XCircle,
} from 'lucide-react';
import { testProviderConnection } from '../services/llm/providers';
import {
  PROVIDER_CATALOG,
  PROVIDER_ORDER,
  type AppSettings,
  type ProviderId,
} from '../types/llm';

interface SettingsModalProps {
  open: boolean;
  settings: AppSettings;
  onSave: (nextSettings: AppSettings) => void;
  onClose: () => void;
}

type TestState = {
  loading: boolean;
  ok?: boolean;
  message?: string;
};

export function SettingsModal({ open, settings, onSave, onClose }: SettingsModalProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  const primarySelectId = useId();
  const proxyCheckboxId = useId();

  const [draft, setDraft] = useState<AppSettings>(settings);
  const [visibleKeys, setVisibleKeys] = useState<Record<ProviderId, boolean>>({
    gemini: false,
    claude: false,
    openai: false,
  });
  const [testStates, setTestStates] = useState<Record<ProviderId, TestState>>({
    gemini: { loading: false },
    claude: { loading: false },
    openai: { loading: false },
  });

  useEffect(() => {
    if (open) {
      setDraft(settings);
      setTestStates({
        gemini: { loading: false },
        claude: { loading: false },
        openai: { loading: false },
      });
    }
  }, [open, settings]);

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;

    if (open && !dialog.open) {
      dialog.showModal();
    } else if (!open && dialog.open) {
      dialog.close();
    }
  }, [open]);

  // Fallback light-dismiss for webviews without native closedby="any" support
  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;

    let pressedOutside = false;
    const isOutside = (e: PointerEvent) => {
      const rect = dialog.getBoundingClientRect();
      return (
        e.clientX < rect.left ||
        e.clientX > rect.right ||
        e.clientY < rect.top ||
        e.clientY > rect.bottom
      );
    };

    const handlePointerDown = (e: PointerEvent) => {
      if (!('closedBy' in HTMLDialogElement.prototype)) {
        pressedOutside = isOutside(e);
      }
    };
    const handlePointerUp = (e: PointerEvent) => {
      if (!('closedBy' in HTMLDialogElement.prototype) && pressedOutside && isOutside(e)) {
        onClose();
      }
    };
    const handleCancel = (e: Event) => {
      e.preventDefault();
      onClose();
    };

    dialog.addEventListener('pointerdown', handlePointerDown);
    dialog.addEventListener('pointerup', handlePointerUp);
    dialog.addEventListener('cancel', handleCancel);
    return () => {
      dialog.removeEventListener('pointerdown', handlePointerDown);
      dialog.removeEventListener('pointerup', handlePointerUp);
      dialog.removeEventListener('cancel', handleCancel);
    };
  }, [onClose]);

  async function handleTestProvider(provider: ProviderId) {
    const apiKey = draft.apiKeys[provider];
    const model = draft.selectedModels[provider] || PROVIDER_CATALOG[provider].defaultModel;

    setTestStates((prev) => ({
      ...prev,
      [provider]: { loading: true },
    }));

    const result = await testProviderConnection({
      provider,
      model,
      apiKey,
      useLocalProxy: draft.useLocalProxy,
    });

    setTestStates((prev) => ({
      ...prev,
      [provider]: {
        loading: false,
        ok: result.ok,
        message: result.message,
      },
    }));
  }

  function handleSubmit(e: FormEvent) {
    e.preventDefault();
    onSave({
      ...draft,
      apiKeys: {
        gemini: draft.apiKeys.gemini.trim(),
        claude: draft.apiKeys.claude.trim(),
        openai: draft.apiKeys.openai.trim(),
      },
    });
    onClose();
  }

  return (
    <dialog
      ref={dialogRef}
      {...({ closedby: 'any' } as Record<string, string>)}
      aria-labelledby={titleId}
      className="m-auto max-h-[90dvh] w-[calc(100%-1.5rem)] max-w-md overflow-y-auto rounded-xl border border-slate-200 bg-white p-0 text-slate-900 shadow-2xl"
    >
      <form onSubmit={handleSubmit} className="flex flex-col gap-4 p-4 sm:p-5">
        <div className="flex items-center justify-between gap-2 border-b border-slate-100 pb-3">
          <div>
            <h1 id={titleId} className="text-base font-semibold text-slate-900">
              AI Provider &amp; Key Settings
            </h1>
            <p className="text-xs text-slate-500">
              Stored locally in browser &amp; Office document settings.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close settings"
            className="flex h-8 w-8 items-center justify-center rounded-lg text-slate-500 hover:bg-slate-100 hover:text-slate-800"
          >
            <X className="h-4 w-4" aria-hidden="true" />
          </button>
        </div>

        <div className="flex flex-col gap-1.5">
          <label
            htmlFor={primarySelectId}
            className="text-xs font-semibold uppercase tracking-wide text-slate-700"
          >
            Default Primary AI Provider
          </label>
          <select
            id={primarySelectId}
            value={draft.primaryProvider}
            onChange={(e) =>
              setDraft((prev) => ({
                ...prev,
                primaryProvider: e.target.value as ProviderId,
              }))
            }
            className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900"
          >
            {PROVIDER_ORDER.map((id) => (
              <option key={id} value={id}>
                {PROVIDER_CATALOG[id].label}
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-col gap-3">
          {PROVIDER_ORDER.map((id) => {
            const meta = PROVIDER_CATALOG[id];
            const inputId = `settings-key-${id}`;
            const status = testStates[id];
            const keyVal = draft.apiKeys[id];
            const isVisible = visibleKeys[id];

            return (
              <div
                key={id}
                className="flex flex-col gap-2 rounded-lg border border-slate-200 bg-slate-50/60 p-3"
              >
                <div className="flex items-center justify-between gap-2">
                  <label htmlFor={inputId} className="text-xs font-semibold text-slate-800">
                    {meta.label}
                  </label>
                  <a
                    href={meta.keyHelpUrl}
                    target="_blank"
                    rel="noreferrer"
                    className="text-[11px] font-medium text-emerald-700 underline hover:text-emerald-800"
                  >
                    Get key
                  </a>
                </div>

                <div className="relative flex items-center">
                  <input
                    id={inputId}
                    type={isVisible ? 'text' : 'password'}
                    value={keyVal}
                    onChange={(e) => {
                      const next = e.target.value;
                      setDraft((prev) => ({
                        ...prev,
                        apiKeys: { ...prev.apiKeys, [id]: next },
                      }));
                    }}
                    placeholder={meta.keyPlaceholder}
                    autoComplete="off"
                    autoCorrect="off"
                    autoCapitalize="none"
                    spellCheck={false}
                    className="min-h-[36px] w-full rounded-md border border-slate-300 bg-white py-1.5 pr-9 pl-2.5 text-xs text-slate-900 placeholder:text-slate-400"
                  />
                  <button
                    type="button"
                    onClick={() =>
                      setVisibleKeys((prev) => ({ ...prev, [id]: !prev[id] }))
                    }
                    aria-pressed={isVisible}
                    aria-label={`${isVisible ? 'Hide' : 'Show'} ${meta.shortLabel} API key`}
                    className="absolute right-1 flex h-7 w-7 items-center justify-center rounded text-slate-500 hover:bg-slate-100"
                  >
                    {isVisible ? (
                      <EyeOff className="h-3.5 w-3.5" aria-hidden="true" />
                    ) : (
                      <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                  </button>
                </div>

                <div className="flex items-center justify-between gap-2">
                  <button
                    type="button"
                    onClick={() => handleTestProvider(id)}
                    disabled={status.loading || !keyVal.trim()}
                    className="min-h-[30px] rounded-md border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-50"
                  >
                    {status.loading ? 'Testing...' : 'Test Connection'}
                  </button>

                  {keyVal.trim() && (
                    <button
                      type="button"
                      onClick={() => {
                        setDraft((prev) => ({
                          ...prev,
                          apiKeys: { ...prev.apiKeys, [id]: '' },
                        }));
                        setTestStates((prev) => ({ ...prev, [id]: { loading: false } }));
                      }}
                      className="inline-flex min-h-[30px] items-center gap-1 rounded-md px-2 py-1 text-[11px] font-medium text-rose-700 hover:bg-rose-50"
                    >
                      <Trash2 className="h-3 w-3" aria-hidden="true" />
                      Clear
                    </button>
                  )}
                </div>

                {status.message && (
                  <p
                    role="status"
                    aria-live="polite"
                    className={`flex items-start gap-1.5 text-[11px] ${
                      status.ok ? 'text-emerald-700' : 'text-rose-700'
                    }`}
                  >
                    {status.ok ? (
                      <CheckCircle2 className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                    ) : (
                      <XCircle className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                    )}
                    <span className="break-words">{status.message}</span>
                  </p>
                )}
              </div>
            );
          })}
        </div>

        <div className="flex items-start gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5">
          <input
            id={proxyCheckboxId}
            type="checkbox"
            checked={draft.useLocalProxy}
            onChange={(e) =>
              setDraft((prev) => ({ ...prev, useLocalProxy: e.target.checked }))
            }
            className="mt-0.5 h-4 w-4 accent-emerald-600"
          />
          <label htmlFor={proxyCheckboxId} className="cursor-pointer text-xs text-slate-700">
            <span className="font-medium text-slate-900">Use Vite local CORS proxy</span>
            <span className="block text-[11px] text-slate-500">
              Optional fallback for local dev (`localhost:3000`) if a corporate WebView blocks direct API calls.
            </span>
          </label>
        </div>

        <div className="flex items-center justify-between gap-2 border-t border-slate-100 pt-3">
          <span className="inline-flex items-center gap-1 text-[11px] text-slate-500">
            <ShieldCheck className="h-3.5 w-3.5 text-emerald-600" aria-hidden="true" />
            Local-only storage
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="min-h-[36px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="min-h-[36px] rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-emerald-700"
            >
              Save Settings
            </button>
          </div>
        </div>
      </form>
    </dialog>
  );
}
