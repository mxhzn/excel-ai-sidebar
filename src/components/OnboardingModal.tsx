import { useEffect, useId, useRef, useState, type FormEvent } from 'react';
import { CheckCircle2, Eye, EyeOff, KeyRound, Sparkles, XCircle } from 'lucide-react';
import { testProviderConnection } from '../services/llm/providers';
import {
  PROVIDER_CATALOG,
  PROVIDER_ORDER,
  type AppSettings,
  type ProviderId,
} from '../types/llm';

interface OnboardingModalProps {
  open: boolean;
  initialSettings: AppSettings;
  onComplete: (nextSettings: AppSettings) => void;
  onSkip: () => void;
}

export function OnboardingModal({
  open,
  initialSettings,
  onComplete,
  onSkip,
}: OnboardingModalProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const titleId = useId();
  const keyInputId = useId();
  const keyHintId = useId();
  const keyErrorId = useId();

  const [provider, setProvider] = useState<ProviderId>(initialSettings.primaryProvider);
  const [apiKey, setApiKey] = useState<string>(initialSettings.apiKeys[initialSettings.primaryProvider] ?? '');
  const [showKey, setShowKey] = useState(false);
  const [touched, setTouched] = useState(false);
  const [testing, setTesting] = useState(false);
  const [testResult, setTestResult] = useState<{ ok: boolean; message: string } | null>(null);

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    if (open && !dialog.open) {
      dialog.showModal();
    } else if (!open && dialog.open) {
      dialog.close();
    }
  }, [open]);

  const meta = PROVIDER_CATALOG[provider];
  const keyMissing = touched && !apiKey.trim();

  async function handleTest() {
    setTouched(true);
    if (!apiKey.trim()) {
      setTestResult({ ok: false, message: 'Enter an API key to test.' });
      return;
    }
    setTesting(true);
    setTestResult(null);
    const result = await testProviderConnection({
      provider,
      model: meta.defaultModel,
      apiKey,
      useLocalProxy: initialSettings.useLocalProxy,
    });
    setTesting(false);
    setTestResult(result);
  }

  function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setTouched(true);
    if (!apiKey.trim()) {
      return;
    }

    onComplete({
      ...initialSettings,
      primaryProvider: provider,
      apiKeys: {
        ...initialSettings.apiKeys,
        [provider]: apiKey.trim(),
      },
    });
  }

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby={titleId}
      className="m-auto w-[calc(100%-1.5rem)] max-w-md rounded-xl border border-slate-200 bg-white p-0 text-slate-900 shadow-2xl"
    >
      <form onSubmit={handleSubmit} className="flex flex-col gap-4 p-4 sm:p-5">
        <div className="flex items-start gap-2.5">
          <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-emerald-100 text-emerald-700">
            <Sparkles className="h-5 w-5" aria-hidden="true" />
          </div>
          <div>
            <h1 id={titleId} className="text-base font-semibold text-slate-900">
              Set up AI Helper for Excel
            </h1>
            <p className="mt-0.5 text-xs text-slate-600">
              Keys stay locally on your device. Every workbook edit shows a diff for approval first.
            </p>
          </div>
        </div>

        <fieldset className="flex flex-col gap-2">
          <legend className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-slate-700">
            1. Primary AI Provider
          </legend>
          <div className="grid grid-cols-1 gap-2">
            {PROVIDER_ORDER.map((id) => {
              const item = PROVIDER_CATALOG[id];
              const radioId = `onboard-provider-${id}`;
              const selected = provider === id;
              return (
                <label
                  key={id}
                  htmlFor={radioId}
                  className={`flex cursor-pointer items-center justify-between rounded-lg border px-3 py-2.5 text-sm transition ${
                    selected
                      ? 'border-emerald-600 bg-emerald-50/70 text-emerald-950 ring-1 ring-emerald-600'
                      : 'border-slate-200 bg-white text-slate-800 hover:bg-slate-50'
                  }`}
                >
                  <span className="flex items-center gap-2.5">
                    <input
                      id={radioId}
                      type="radio"
                      name="primaryProvider"
                      value={id}
                      checked={selected}
                      onChange={() => {
                        setProvider(id);
                        setApiKey(initialSettings.apiKeys[id] ?? '');
                        setTestResult(null);
                      }}
                      className="h-4 w-4 accent-emerald-600"
                    />
                    <span className="font-medium">{item.label}</span>
                  </span>
                  <span className="text-[11px] text-slate-500">{item.defaultModel}</span>
                </label>
              );
            })}
          </div>
        </fieldset>

        <div className="flex flex-col gap-1.5">
          <label htmlFor={keyInputId} className="text-xs font-semibold uppercase tracking-wide text-slate-700">
            2. {meta.label} API Key <span aria-hidden="true">*</span>
          </label>
          <p id={keyHintId} className="text-xs text-slate-600">
            Create or copy a key from{' '}
            <a
              href={meta.keyHelpUrl}
              target="_blank"
              rel="noreferrer"
              className="font-medium text-emerald-700 underline hover:text-emerald-800"
            >
              {meta.keyHelpLabel}
            </a>
            .
          </p>
          <div className="relative flex items-center">
            <KeyRound
              className="pointer-events-none absolute left-2.5 h-4 w-4 text-slate-400"
              aria-hidden="true"
            />
            <input
              id={keyInputId}
              name="apiKey"
              type={showKey ? 'text' : 'password'}
              value={apiKey}
              onChange={(e) => {
                setApiKey(e.target.value);
                if (testResult) setTestResult(null);
              }}
              onBlur={() => setTouched(true)}
              placeholder={meta.keyPlaceholder}
              required
              autoComplete="off"
              autoCorrect="off"
              autoCapitalize="none"
              spellCheck={false}
              aria-invalid={keyMissing ? 'true' : undefined}
              aria-describedby={keyMissing ? `${keyHintId} ${keyErrorId}` : keyHintId}
              className="min-h-[40px] w-full rounded-lg border border-slate-300 bg-white py-2 pr-10 pl-8 text-sm text-slate-900 placeholder:text-slate-400"
            />
            <button
              type="button"
              onClick={() => setShowKey((prev) => !prev)}
              aria-pressed={showKey}
              aria-label={showKey ? 'Hide API key' : 'Show API key'}
              className="absolute right-1.5 flex h-8 w-8 items-center justify-center rounded-md text-slate-500 hover:bg-slate-100 hover:text-slate-800"
            >
              {showKey ? (
                <EyeOff className="h-4 w-4" aria-hidden="true" />
              ) : (
                <Eye className="h-4 w-4" aria-hidden="true" />
              )}
            </button>
          </div>
          {keyMissing && (
            <p id={keyErrorId} role="alert" className="text-xs font-medium text-rose-600">
              Please enter your {meta.shortLabel} API key to continue.
            </p>
          )}
        </div>

        {testResult && (
          <div
            role="status"
            aria-live="polite"
            className={`flex items-start gap-2 rounded-lg border px-3 py-2 text-xs ${
              testResult.ok
                ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                : 'border-rose-200 bg-rose-50 text-rose-900'
            }`}
          >
            {testResult.ok ? (
              <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" aria-hidden="true" />
            ) : (
              <XCircle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" aria-hidden="true" />
            )}
            <span className="break-words">{testResult.message}</span>
          </div>
        )}

        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 pt-3">
          <button
            type="button"
            onClick={handleTest}
            disabled={testing}
            className="min-h-[36px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60"
          >
            {testing ? 'Testing...' : 'Test Connection'}
          </button>

          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onSkip}
              className="min-h-[36px] rounded-lg px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:bg-slate-100"
            >
              Skip
            </button>
            <button
              type="submit"
              className="min-h-[36px] rounded-lg bg-emerald-600 px-3.5 py-1.5 text-xs font-semibold text-white shadow-sm hover:bg-emerald-700"
            >
              Save &amp; Start
            </button>
          </div>
        </div>
      </form>
    </dialog>
  );
}
