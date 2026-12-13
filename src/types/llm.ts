export type ProviderId = 'gemini' | 'claude' | 'openai';

export interface ProviderMetadata {
  id: ProviderId;
  label: string;
  shortLabel: string;
  defaultModel: string;
  models: string[];
  keyPlaceholder: string;
  keyHelpUrl: string;
  keyHelpLabel: string;
}

export const PROVIDER_CATALOG: Record<ProviderId, ProviderMetadata> = {
  gemini: {
    id: 'gemini',
    label: 'Google Gemini',
    shortLabel: 'Gemini',
    defaultModel: 'gemini-2.5-flash',
    models: ['gemini-2.5-pro', 'gemini-2.5-flash'],
    keyPlaceholder: 'AIza...',
    keyHelpUrl: 'https://aistudio.google.com/apikey',
    keyHelpLabel: 'Google AI Studio',
  },
  claude: {
    id: 'claude',
    label: 'Anthropic Claude',
    shortLabel: 'Claude',
    defaultModel: 'claude-sonnet-4-5',
    models: ['claude-sonnet-4-5', 'claude-opus-4-5', 'claude-haiku-4-5'],
    keyPlaceholder: 'sk-ant-...',
    keyHelpUrl: 'https://console.anthropic.com/settings/keys',
    keyHelpLabel: 'Anthropic Console',
  },
  openai: {
    id: 'openai',
    label: 'OpenAI ChatGPT',
    shortLabel: 'ChatGPT',
    defaultModel: 'gpt-4o',
    models: ['gpt-4o', 'o3-mini', 'gpt-4.1'],
    keyPlaceholder: 'sk-...',
    keyHelpUrl: 'https://platform.openai.com/api-keys',
    keyHelpLabel: 'OpenAI Platform',
  },
};

export const PROVIDER_ORDER: ProviderId[] = ['gemini', 'claude', 'openai'];

export interface AppSettings {
  primaryProvider: ProviderId;
  apiKeys: Record<ProviderId, string>;
  selectedModels: Record<ProviderId, string>;
  useLocalProxy: boolean;
}

export interface ChatTurn {
  role: 'user' | 'assistant';
  content: string;
}
