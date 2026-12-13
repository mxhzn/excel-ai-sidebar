import { PROVIDER_CATALOG, type AppSettings, type ProviderId } from '../../types/llm';

const STORAGE_KEY = 'excel-ai-helper:settings:v1';
const OFFICE_SETTINGS_KEY = 'aiHelperSettings';

export function getDefaultSettings(): AppSettings {
  return {
    primaryProvider: 'gemini',
    apiKeys: {
      gemini: '',
      claude: '',
      openai: '',
    },
    selectedModels: {
      gemini: PROVIDER_CATALOG.gemini.defaultModel,
      claude: PROVIDER_CATALOG.claude.defaultModel,
      openai: PROVIDER_CATALOG.openai.defaultModel,
    },
    useLocalProxy: false,
  };
}

const DEPRECATED_GEMINI_MODELS = new Set([
  'gemini-2.5-flash',
  'gemini-2.5-pro',
  'gemini-2.0-flash',
  'gemini-2.0-flash-lite',
  'gemini-1.5-pro',
  'gemini-1.5-flash',
]);

function resolveGeminiModel(saved: unknown, fallback: string): string {
  if (typeof saved !== 'string' || !saved.trim()) return fallback;
  const trimmed = saved.trim();
  if (DEPRECATED_GEMINI_MODELS.has(trimmed)) {
    return trimmed === 'gemini-2.5-flash' || trimmed === 'gemini-2.0-flash-lite'
      ? 'gemini-3.5-flash-lite'
      : fallback;
  }
  return trimmed;
}

function normalizeSettings(raw: unknown): AppSettings {
  const defaults = getDefaultSettings();
  if (!raw || typeof raw !== 'object') {
    return defaults;
  }

  const record = raw as Partial<AppSettings>;
  const primaryProvider: ProviderId =
    record.primaryProvider === 'gemini' ||
    record.primaryProvider === 'claude' ||
    record.primaryProvider === 'openai'
      ? record.primaryProvider
      : defaults.primaryProvider;

  return {
    primaryProvider,
    apiKeys: {
      gemini: typeof record.apiKeys?.gemini === 'string' ? record.apiKeys.gemini : '',
      claude: typeof record.apiKeys?.claude === 'string' ? record.apiKeys.claude : '',
      openai: typeof record.apiKeys?.openai === 'string' ? record.apiKeys.openai : '',
    },
    selectedModels: {
      gemini: resolveGeminiModel(
        record.selectedModels?.gemini,
        defaults.selectedModels.gemini
      ),
      claude:
        typeof record.selectedModels?.claude === 'string' && record.selectedModels.claude.trim()
          ? record.selectedModels.claude.trim()
          : defaults.selectedModels.claude,
      openai:
        typeof record.selectedModels?.openai === 'string' && record.selectedModels.openai.trim()
          ? record.selectedModels.openai.trim()
          : defaults.selectedModels.openai,
    },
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

export function hasAnyConfiguredKey(settings: AppSettings): boolean {
  return Boolean(
    settings.apiKeys.gemini.trim() ||
      settings.apiKeys.claude.trim() ||
      settings.apiKeys.openai.trim()
  );
}
