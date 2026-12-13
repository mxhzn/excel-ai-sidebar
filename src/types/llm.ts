export type ProviderId = 'gemini' | 'openrouter' | 'ollama' | 'claude' | 'openai';

export interface ProviderMetadata {
  id: ProviderId;
  label: string;
  shortLabel: string;
  defaultModel: string;
  models: string[];
  requiresApiKey: boolean;
  keyPlaceholder: string;
  keyHelpUrl: string;
  keyHelpLabel: string;
  badgeText?: string;
  badgeVariant?: 'free' | 'local';
}

export const DEFAULT_OLLAMA_BASE_URL = 'http://localhost:11434';
export const DEFAULT_OLLAMA_MODELS = ['llama3.2', 'qwen2.5-coder', 'gemma3'];

export const PROVIDER_CATALOG: Record<ProviderId, ProviderMetadata> = {
  gemini: {
    id: 'gemini',
    label: 'Google Gemini (AI Studio)',
    shortLabel: 'Gemini',
    defaultModel: 'gemini-4-hydrogen',
    models: [
      'gemini-4-hydrogen',
      'gemini-4-neon',
      'gemini-4-carbon',
      'gemini-3.5-flash-lite',
    ],
    requiresApiKey: true,
    keyPlaceholder: 'AIza...',
    keyHelpUrl: 'https://aistudio.google.com/apikey',
    keyHelpLabel: 'Google AI Studio',
    badgeText: 'Free Tier Available',
    badgeVariant: 'free',
  },
  openrouter: {
    id: 'openrouter',
    label: 'OpenRouter',
    shortLabel: 'OpenRouter (Free)',
    defaultModel: 'openrouter/free',
    models: [
      'openrouter/free',
      'google/gemini-2.0-flash-exp:free',
      'meta-llama/llama-3.3-70b-instruct:free',
      'qwen/qwen-2.5-72b-instruct:free',
    ],
    requiresApiKey: true,
    keyPlaceholder: 'sk-or-v1-...',
    keyHelpUrl: 'https://openrouter.ai/keys',
    keyHelpLabel: 'OpenRouter Keys',
    badgeText: 'Free Tier Available',
    badgeVariant: 'free',
  },
  ollama: {
    id: 'ollama',
    label: 'Ollama (Local)',
    shortLabel: 'Ollama (Local)',
    defaultModel: 'llama3.2',
    models: DEFAULT_OLLAMA_MODELS,
    requiresApiKey: false,
    keyPlaceholder: '',
    keyHelpUrl: 'https://ollama.com/download',
    keyHelpLabel: 'Download Ollama',
    badgeText: '100% Free & Offline',
    badgeVariant: 'local',
  },
  claude: {
    id: 'claude',
    label: 'Anthropic Claude',
    shortLabel: 'Claude',
    defaultModel: 'claude-sonnet-5-5',
    models: [
      'claude-sonnet-5-5',
      'claude-opus-5-5',
      'claude-haiku-5-5',
      'claude-fable-5-2',
    ],
    requiresApiKey: true,
    keyPlaceholder: 'sk-ant-...',
    keyHelpUrl: 'https://console.anthropic.com/settings/keys',
    keyHelpLabel: 'Anthropic Console',
  },
  openai: {
    id: 'openai',
    label: 'OpenAI ChatGPT',
    shortLabel: 'ChatGPT',
    defaultModel: 'gpt-6.2-sol',
    models: [
      'gpt-6.2-sol',
      'gpt-6.3-astra',
      'gpt-6.1-terra',
      'gpt-5.6',
      'gpt-4.1',
      'o3-mini',
    ],
    requiresApiKey: true,
    keyPlaceholder: 'sk-...',
    keyHelpUrl: 'https://platform.openai.com/api-keys',
    keyHelpLabel: 'OpenAI Platform',
  },
};

export const PROVIDER_ORDER: ProviderId[] = [
  'gemini',
  'openrouter',
  'ollama',
  'claude',
  'openai',
];

export interface AppSettings {
  primaryProvider: ProviderId;
  apiKeys: Record<ProviderId, string>;
  selectedModels: Record<ProviderId, string>;
  ollamaBaseUrl: string;
  cachedOllamaModels: string[];
  onboardingCompleted: boolean;
  useLocalProxy: boolean;
}

export interface ChatTurn {
  role: 'user' | 'assistant';
  content: string;
}
