import type { WorkbookContext } from '../../types/excel';
import { PROVIDER_CATALOG, type ChatTurn, type ProviderId } from '../../types/llm';
import type { ProposalPlan } from '../../types/proposal';
import { parseProposalJson } from './jsonParser';
import {
  SYSTEM_PROMPT,
  buildConversationHistory,
  buildUserMessageWithContext,
} from './promptBuilder';

export interface GenerateProposalParams {
  provider: ProviderId;
  model: string;
  apiKey: string;
  prompt: string;
  context: WorkbookContext | null;
  history: ChatTurn[];
  useLocalProxy?: boolean;
}

export interface TestConnectionParams {
  provider: ProviderId;
  model: string;
  apiKey: string;
  useLocalProxy?: boolean;
}

function getEndpointBase(provider: ProviderId, useLocalProxy?: boolean): string {
  if (useLocalProxy) {
    if (provider === 'gemini') return '/__proxy/gemini';
    if (provider === 'claude') return '/__proxy/anthropic';
    return '/__proxy/openai';
  }
  if (provider === 'gemini') return 'https://generativelanguage.googleapis.com';
  if (provider === 'claude') return 'https://api.anthropic.com';
  return 'https://api.openai.com';
}

async function extractErrorDetail(res: Response): Promise<string> {
  try {
    const text = await res.text();
    try {
      const json = JSON.parse(text) as { error?: { message?: string }; message?: string };
      return json.error?.message || json.message || text || `HTTP ${res.status}`;
    } catch {
      return text || `HTTP ${res.status}`;
    }
  } catch {
    return `HTTP ${res.status} ${res.statusText}`;
  }
}

async function callGemini(params: {
  model: string;
  apiKey: string;
  systemPrompt: string;
  turns: ChatTurn[];
  useLocalProxy?: boolean;
  expectJson: boolean;
}): Promise<string> {
  const base = getEndpointBase('gemini', params.useLocalProxy);
  const url = `${base}/v1beta/models/${encodeURIComponent(params.model)}:generateContent`;

  const contents = params.turns.map((turn) => ({
    role: turn.role === 'assistant' ? 'model' : 'user',
    parts: [{ text: turn.content }],
  }));

  const body: Record<string, unknown> = {
    systemInstruction: {
      parts: [{ text: params.systemPrompt }],
    },
    contents,
    generationConfig: params.expectJson
      ? {
          temperature: 0.2,
          responseMimeType: 'application/json',
        }
      : {
          temperature: 0.1,
          maxOutputTokens: 32,
        },
  };

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-goog-api-key': params.apiKey.trim(),
    },
    body: JSON.stringify(body),
  });

  if (!res.ok) {
    const detail = await extractErrorDetail(res);
    throw new Error(`Gemini API error (${res.status}): ${detail}`);
  }

  const data = (await res.json()) as {
    candidates?: Array<{
      content?: { parts?: Array<{ text?: string }> };
    }>;
  };

  const text = data.candidates?.[0]?.content?.parts
    ?.map((part) => part.text ?? '')
    .join('')
    .trim();

  if (!text) {
    throw new Error('Gemini returned an empty response.');
  }

  return text;
}

async function callClaude(params: {
  model: string;
  apiKey: string;
  systemPrompt: string;
  turns: ChatTurn[];
  useLocalProxy?: boolean;
  maxTokens: number;
}): Promise<string> {
  const base = getEndpointBase('claude', params.useLocalProxy);
  const url = `${base}/v1/messages`;

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': params.apiKey.trim(),
      'anthropic-version': '2023-06-01',
      'anthropic-dangerous-direct-browser-access': 'true',
    },
    body: JSON.stringify({
      model: params.model,
      max_tokens: params.maxTokens,
      system: params.systemPrompt,
      messages: params.turns.map((turn) => ({
        role: turn.role,
        content: turn.content,
      })),
    }),
  });

  if (!res.ok) {
    const detail = await extractErrorDetail(res);
    throw new Error(`Claude API error (${res.status}): ${detail}`);
  }

  const data = (await res.json()) as {
    content?: Array<{ type?: string; text?: string }>;
  };

  const text = data.content
    ?.filter((block) => block.type === 'text')
    .map((block) => block.text ?? '')
    .join('')
    .trim();

  if (!text) {
    throw new Error('Claude returned an empty response.');
  }

  return text;
}

function isOpenAiReasoningModel(model: string): boolean {
  const lower = model.toLowerCase();
  return lower.startsWith('o1') || lower.startsWith('o3') || lower.startsWith('o4');
}

async function callOpenAi(params: {
  model: string;
  apiKey: string;
  systemPrompt: string;
  turns: ChatTurn[];
  useLocalProxy?: boolean;
  expectJson: boolean;
  maxTokens: number;
}): Promise<string> {
  const base = getEndpointBase('openai', params.useLocalProxy);
  const url = `${base}/v1/chat/completions`;
  const reasoning = isOpenAiReasoningModel(params.model);

  const payload: Record<string, unknown> = {
    model: params.model,
    messages: [
      { role: reasoning ? 'developer' : 'system', content: params.systemPrompt },
      ...params.turns.map((turn) => ({
        role: turn.role,
        content: turn.content,
      })),
    ],
  };

  if (reasoning) {
    payload.max_completion_tokens = params.maxTokens;
  } else {
    payload.max_tokens = params.maxTokens;
    payload.temperature = 0.2;
    if (params.expectJson) {
      payload.response_format = { type: 'json_object' };
    }
  }

  const res = await fetch(url, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${params.apiKey.trim()}`,
    },
    body: JSON.stringify(payload),
  });

  if (!res.ok) {
    const detail = await extractErrorDetail(res);
    throw new Error(`OpenAI API error (${res.status}): ${detail}`);
  }

  const data = (await res.json()) as {
    choices?: Array<{
      message?: { content?: string | null };
    }>;
  };

  const text = data.choices?.[0]?.message?.content?.trim();
  if (!text) {
    throw new Error('OpenAI returned an empty response.');
  }

  return text;
}

export async function generateProposal(params: GenerateProposalParams): Promise<ProposalPlan> {
  const key = params.apiKey.trim();
  if (!key) {
    throw new Error(`No API key configured for ${params.provider}. Open Settings to add one.`);
  }

  const historyTurns = buildConversationHistory(params.history);
  const userContent = buildUserMessageWithContext(params.prompt, params.context);
  const turns: ChatTurn[] = [...historyTurns, { role: 'user', content: userContent }];

  let rawResponse: string;
  if (params.provider === 'gemini') {
    rawResponse = await callGemini({
      model: params.model,
      apiKey: key,
      systemPrompt: SYSTEM_PROMPT,
      turns,
      useLocalProxy: params.useLocalProxy,
      expectJson: true,
    });
  } else if (params.provider === 'claude') {
    rawResponse = await callClaude({
      model: params.model,
      apiKey: key,
      systemPrompt: SYSTEM_PROMPT,
      turns,
      useLocalProxy: params.useLocalProxy,
      maxTokens: 4096,
    });
  } else {
    rawResponse = await callOpenAi({
      model: params.model,
      apiKey: key,
      systemPrompt: SYSTEM_PROMPT,
      turns,
      useLocalProxy: params.useLocalProxy,
      expectJson: true,
      maxTokens: 4096,
    });
  }

  return parseProposalJson(rawResponse);
}

export async function testProviderConnection(
  params: TestConnectionParams
): Promise<{ ok: boolean; message: string }> {
  const key = params.apiKey.trim();
  if (!key) {
    return { ok: false, message: 'Enter an API key first.' };
  }

  const testTurns: ChatTurn[] = [{ role: 'user', content: 'Reply with OK.' }];
  const testSystem = 'You are a connectivity check. Reply briefly with OK.';

  try {
    if (params.provider === 'gemini') {
      await callGemini({
        model: params.model,
        apiKey: key,
        systemPrompt: testSystem,
        turns: testTurns,
        useLocalProxy: params.useLocalProxy,
        expectJson: false,
      });
    } else if (params.provider === 'claude') {
      await callClaude({
        model: params.model,
        apiKey: key,
        systemPrompt: testSystem,
        turns: testTurns,
        useLocalProxy: params.useLocalProxy,
        maxTokens: 24,
      });
    } else {
      await callOpenAi({
        model: params.model,
        apiKey: key,
        systemPrompt: testSystem,
        turns: testTurns,
        useLocalProxy: params.useLocalProxy,
        expectJson: false,
        maxTokens: 24,
      });
    }
    return { ok: true, message: `Connected (${params.model})` };
  } catch (error) {
    return {
      ok: false,
      message: error instanceof Error ? error.message : 'Connection failed.',
    };
  }
}

const GEMINI_EXCLUDED_PATTERNS = [
  'embedding',
  'aqa',
  'imagen',
  'veo',
  'lyria',
  'tts',
  'image',
  'transcribe',
  'genie',
  'live',
  'robotics',
  'gemini-1.',
  'gemini-2.',
];

const OPENAI_EXCLUDED_PATTERNS = [
  'audio',
  'realtime',
  'transcribe',
  'tts',
  'image',
  'search',
  'embedding',
  'whisper',
  'dall-e',
  'moderation',
  'codex-mini',
];

function prioritizeKnownModels(liveIds: string[], preferredOrder: string[]): string[] {
  const unique = Array.from(new Set(liveIds));
  const preferredSet = new Set(preferredOrder);
  const head = preferredOrder.filter((id) => unique.includes(id));
  const tail = unique.filter((id) => !preferredSet.has(id)).sort((a, b) => b.localeCompare(a));
  return [...head, ...tail];
}

export async function fetchAvailableModels(params: {
  provider: ProviderId;
  apiKey: string;
  useLocalProxy?: boolean;
}): Promise<string[]> {
  const key = params.apiKey.trim();
  const fallback = PROVIDER_CATALOG[params.provider].models;
  if (!key) return fallback;

  const base = getEndpointBase(params.provider, params.useLocalProxy);

  try {
    if (params.provider === 'gemini') {
      const res = await fetch(`${base}/v1beta/models?pageSize=100`, {
        headers: { 'x-goog-api-key': key },
      });
      if (!res.ok) return fallback;
      const data = (await res.json()) as {
        models?: Array<{
          name?: string;
          supportedGenerationMethods?: string[];
        }>;
      };
      const ids = (data.models ?? [])
        .filter((m) => m.supportedGenerationMethods?.includes('generateContent'))
        .map((m) => (m.name ?? '').replace(/^models\//, ''))
        .filter(
          (id) =>
            id.startsWith('gemini-') &&
            !GEMINI_EXCLUDED_PATTERNS.some((pat) => id.toLowerCase().includes(pat))
        );
      return ids.length > 0 ? prioritizeKnownModels(ids, fallback) : fallback;
    }

    if (params.provider === 'claude') {
      const res = await fetch(`${base}/v1/models`, {
        headers: {
          'x-api-key': key,
          'anthropic-version': '2023-06-01',
          'anthropic-dangerous-direct-browser-access': 'true',
        },
      });
      if (!res.ok) return fallback;
      const data = (await res.json()) as {
        data?: Array<{ id?: string }>;
      };
      const ids = (data.data ?? [])
        .map((m) => m.id ?? '')
        .filter((id) => id.startsWith('claude-'));
      return ids.length > 0 ? prioritizeKnownModels(ids, fallback) : fallback;
    }

    const res = await fetch(`${base}/v1/models`, {
      headers: { Authorization: `Bearer ${key}` },
    });
    if (!res.ok) return fallback;
    const data = (await res.json()) as {
      data?: Array<{ id?: string }>;
    };
    const ids = (data.data ?? [])
      .map((m) => m.id ?? '')
      .filter(
        (id) =>
          (id.startsWith('gpt-') ||
            id.startsWith('o1') ||
            id.startsWith('o3') ||
            id.startsWith('o4') ||
            id.startsWith('chatgpt-')) &&
          !OPENAI_EXCLUDED_PATTERNS.some((pat) => id.toLowerCase().includes(pat))
      );
    return ids.length > 0 ? prioritizeKnownModels(ids, fallback) : fallback;
  } catch {
    return fallback;
  }
}
