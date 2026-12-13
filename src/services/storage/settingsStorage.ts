import {
  DEFAULT_OLLAMA_BASE_URL,
  PROVIDER_CATALOG,
  PROVIDER_ORDER,
  type AppSettings,
  type ProviderId,
} from '../../types/llm';

const STORAGE_KEY = 'excel-ai-helper:settings:v1';
const OFFICE_SETTINGS_KEY = 'aiHelperSettings';

const DEPRECATED_GEMINI_MODELS = new Set([
  'gemini-2.5-flash',
  'gemini-2.5-pro',
  'gemini-2.0-flash',
  'gemini-2.0-flash-lite',
  'gemini-1.5-pro',
  'gemini-1.5-flash',
]);

export function getDefaultSettings(): AppSettings {
  return {
    primaryProvider: 'gemini',
    apiKeys: {
      gemini: '',
      openrouter: '',
      ollama: '',
      claude: '',
      openai: '',
    },
    selectedModels: {
      gemini: PROVIDER_CATALOG.gemini.defaultModel,
      openrouter: PROVIDER_CATALOG.openrouter.defaultModel,
      ollama: PROVIDER_CATALOG.ollama.defaultModel,
      claude: PROVIDER_CATALOG.claude.defaultModel,
      openai: PROVIDER_CATALOG.openai.defaultModel,
    },
    ollamaBaseUrl: DEFAULT_OLLAMA_BASE_URL,
    cachedOllamaModels: [],
    onboardingCompleted: false,
    useLocalProxy: false,
  };
}

function resolveModel(provider: ProviderId, saved: unknown, fallback: string): string {
  if (typeof saved !== 'string' || !saved.trim()) return fallback;
  const trimmed = saved.trim();
  if (provider === 'gemini' && DEPRECATED_GEMINI_MODELS.has(trimmed)) {
    return trimmed === 'gemini-2.5-flash' || trimmed === 'gemini-2.0-flash-lite'
      ? 'gemini-3.5-flash-lite'
      : fallback;
  }
  return trimmed;
}

export function normalizeOllamaUrl(rawUrl: string): string {
  const trimmed = rawUrl.trim().replace(/\/+$/, '');
  return trimmed || DEFAULT_OLLAMA_BASE_URL;
}

function normalizeSettings(raw: unknown): AppSettings {
  const defaults = getDefaultSettings();
  if (!raw || typeof raw !== 'object') {
    return defaults;
  }

  const record = raw as Partial<AppSettings>;
  const primaryProvider: ProviderId = PROVIDER_ORDER.includes(
    record.primaryProvider as ProviderId
  )
    ? (record.primaryProvider as ProviderId)
    : defaults.primaryProvider;

  const apiKeys = { ...defaults.apiKeys };
  const selectedModels = { ...defaults.selectedModels };
  for (const id of PROVIDER_ORDER) {
    const rawKey = record.apiKeys?.[id];
    apiKeys[id] = typeof rawKey === 'string' ? rawKey : '';
    selectedModels[id] = resolveModel(
      id,
      record.selectedModels?.[id],
      defaults.selectedModels[id]
    );
  }

  const cachedOllamaModels = Array.isArray(record.cachedOllamaModels)
    ? Array.from(
        new Set(
          record.cachedOllamaModels
            .filter((m): m is string => typeof m === 'string' && Boolean(m.trim()))
            .map((m) => m.trim())
        )
      )
    : [];

  const hasAnyKey = Boolean(
    apiKeys.gemini.trim() ||
      apiKeys.openrouter.trim() ||
      apiKeys.claude.trim() ||
      apiKeys.openai.trim()
  );

  return {
    primaryProvider,
    apiKeys,
    selectedModels,
    ollamaBaseUrl:
      typeof record.ollamaBaseUrl === 'string' && record.ollamaBaseUrl.trim()
        ? normalizeOllamaUrl(record.ollamaBaseUrl)
        : DEFAULT_OLLAMA_BASE_URL,
    cachedOllamaModels,
    onboardingCompleted: Boolean(record.onboardingCompleted || hasAnyKey),
    useLocalProxy: Boolean(record.useLocalProxy),
  };
}

export function loadSettings(): AppSettings {
  try {
    const rawLocal = window.localStorage.getItem(STORAGE_KEY);
    if (rawLocal) {
      return normalizeSettings(JSON.parse(rawLocal));
    }
  } catch {
    // Ignore storage read errors in restricted webviews
  }

  try {
    if (typeof Office !== 'undefined' && Office.context?.document?.settings) {
      const officeVal = Office.context.document.settings.get(OFFICE_SETTINGS_KEY);
      if (officeVal) {
        return normalizeSettings(officeVal);
      }
    }
  } catch {
    // Ignore Office settings unavailability outside Excel
  }

  return getDefaultSettings();
}

export function saveSettings(settings: AppSettings): void {
  const normalized = normalizeSettings(settings);
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(normalized));
  } catch {
    // Ignore localStorage quota/restriction errors
  }

  try {
    if (typeof Office !== 'undefined' && Office.context?.document?.settings) {
      Office.context.document.settings.set(OFFICE_SETTINGS_KEY, normalized);
      Office.context.document.settings.saveAsync();
    }
  } catch {
    // Ignore Office settings unavailability outside Excel
  }
}

export function hasConfiguredProvider(settings: AppSettings): boolean {
  if (settings.onboardingCompleted) return true;
  if (settings.primaryProvider === 'ollama' && settings.cachedOllamaModels.length > 0) {
    return true;
  }
  return Boolean(
    settings.apiKeys.gemini.trim() ||
      settings.apiKeys.openrouter.trim() ||
      settings.apiKeys.claude.trim() ||
      settings.apiKeys.openai.trim()
  );
}
