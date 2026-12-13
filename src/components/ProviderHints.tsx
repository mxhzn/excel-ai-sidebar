import { PROVIDER_CATALOG, type ProviderId } from '../types/llm';

export function ProviderBadge({ provider }: { provider: ProviderId }) {
  const meta = PROVIDER_CATALOG[provider];
  if (!meta.badgeText) return null;

  const badgeClasses =
    meta.badgeVariant === 'local'
      ? 'border-teal-200 bg-teal-50 text-teal-800'
      : 'border-emerald-200 bg-emerald-50 text-emerald-800';

  return (
    <span
      className={`inline-flex shrink-0 items-center rounded-full border px-2 py-0.5 text-[10px] font-semibold ${badgeClasses}`}
    >
      {meta.badgeText}
    </span>
  );
}

export function ProviderGuideNote({ provider }: { provider: ProviderId }) {
  const meta = PROVIDER_CATALOG[provider];

  if (provider === 'gemini') {
    return (
      <div className="rounded-md border border-emerald-200 bg-emerald-50/70 px-2.5 py-2 text-[11px] leading-relaxed text-emerald-950">
        <p className="font-medium">
          1. Sign in with your free Google account &rarr; 2. Click &lsquo;Create API Key&rsquo; (no credit card required).
        </p>
        <a
          href={meta.keyHelpUrl}
          target="_blank"
          rel="noreferrer"
          className="mt-1 inline-block font-semibold text-emerald-700 underline hover:text-emerald-900"
        >
          Open Google AI Studio &rarr;
        </a>
      </div>
    );
  }

  if (provider === 'openrouter') {
    return (
      <p className="text-[11px] leading-relaxed text-slate-600">
        Models ending in <code className="rounded bg-slate-100 px-1 font-mono text-slate-800">:free</code> require zero credits.{' '}
        <a
          href={meta.keyHelpUrl}
          target="_blank"
          rel="noreferrer"
          className="font-semibold text-emerald-700 underline hover:text-emerald-900"
        >
          Get a free key at openrouter.ai/keys
        </a>
      </p>
    );
  }

  if (provider === 'ollama') {
    return (
      <p className="text-[11px] leading-relaxed text-slate-600">
        Runs 100% locally with no API key. If requests are blocked by CORS, set{' '}
        <code className="rounded bg-slate-100 px-1 font-mono text-slate-800">OLLAMA_ORIGINS=*</code>{' '}
        and restart Ollama.
      </p>
    );
  }

  return (
    <p className="text-[11px] text-slate-600">
      Get an API key from{' '}
      <a
        href={meta.keyHelpUrl}
        target="_blank"
        rel="noreferrer"
        className="font-semibold text-emerald-700 underline hover:text-emerald-900"
      >
        {meta.keyHelpLabel}
      </a>
      .
    </p>
  );
}
