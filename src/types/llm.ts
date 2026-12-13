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
    defaultModel: 'gemini-4-hydrogen',
    models: [
      'gemini-4-hydrogen',
      'gemini-4-neon',
      'gemini-4-carbon',
      'gemini-3.5-flash-lite',
    ],
    keyPlaceholder: 'AIza...',
    keyHelpUrl: 'https://aistudio.google.com/apikey',
    keyHelpLabel: 'Google AI Studio',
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
