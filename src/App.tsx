import { useCallback, useEffect, useState } from 'react';
import { ChatPane, type ChatMessage } from './components/ChatPane';
import { OnboardingModal } from './components/OnboardingModal';
import { SettingsModal } from './components/SettingsModal';
import { TopHeader } from './components/TopHeader';
import {
  applyProposal,
  hydrateProposalDiffs,
  initializeOfficeHost,
  readWorkbookContext,
  revertLastChange,
  subscribeSelectionChanges,
} from './services/excel/excelBridge';
import { fetchAvailableModels, generateProposal } from './services/llm/providers';
import {
  hasConfiguredProvider,
  loadSettings,
  saveSettings,
} from './services/storage/settingsStorage';
import type { ContextScope, UndoSnapshot, WorkbookContext } from './types/excel';
import {
  DEFAULT_OLLAMA_MODELS,
  PROVIDER_CATALOG,
  type AppSettings,
  type ChatTurn,
  type ProviderId,
} from './types/llm';

export function App() {
  const [settings, setSettings] = useState<AppSettings>(() => loadSettings());
  const [activeProvider, setActiveProvider] = useState<ProviderId>(
    () => loadSettings().primaryProvider
  );
  const [onboardingOpen, setOnboardingOpen] = useState<boolean>(
    () => !hasConfiguredProvider(loadSettings())
  );
  const [settingsOpen, setSettingsOpen] = useState(false);

  const [contextScope, setContextScope] = useState<ContextScope>('selection');
  const [workbookContext, setWorkbookContext] = useState<WorkbookContext | null>(null);
  const [contextLoading, setContextLoading] = useState(false);

  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [promptInput, setPromptInput] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [modelsByProvider, setModelsByProvider] = useState<Record<ProviderId, string[]>>(() => {
    const initial = loadSettings();
    return {
      gemini: PROVIDER_CATALOG.gemini.models,
      openrouter: PROVIDER_CATALOG.openrouter.models,
      ollama:
        initial.cachedOllamaModels.length > 0
          ? initial.cachedOllamaModels
          : DEFAULT_OLLAMA_MODELS,
      claude: PROVIDER_CATALOG.claude.models,
      openai: PROVIDER_CATALOG.openai.models,
    };
  });
  const [modelsLoading, setModelsLoading] = useState(false);
  const [lastUndo, setLastUndo] = useState<{
    snapshot: UndoSnapshot;
    proposalMessageId: string;
  } | null>(null);
  const [reverting, setReverting] = useState(false);

  const refreshContext = useCallback(
    async (scopeOverride?: ContextScope) => {
      const targetScope = scopeOverride ?? contextScope;
      setContextLoading(true);
      try {
        const ctx = await readWorkbookContext(targetScope);
        setWorkbookContext(ctx);
      } catch {
        // Keep previous context if a transient Excel read fails while editing a cell
      } finally {
        setContextLoading(false);
      }
    },
    [contextScope]
  );

  useEffect(() => {
    let cleanup: (() => void) | undefined;

    initializeOfficeHost().then(() => {
      const loaded = loadSettings();
      setSettings(loaded);
      setActiveProvider(loaded.primaryProvider);
      setOnboardingOpen(!hasConfiguredProvider(loaded));

      refreshContext();
      cleanup = subscribeSelectionChanges(() => {
        refreshContext();
      });
    });

    return () => {
      cleanup?.();
    };
  }, [refreshContext]);

  const activeModel =
    settings.selectedModels[activeProvider] || PROVIDER_CATALOG[activeProvider].defaultModel;
  const activeApiKey = settings.apiKeys[activeProvider] ?? '';
  const requiresApiKey = PROVIDER_CATALOG[activeProvider].requiresApiKey;

  // Dynamically sync live available models whenever the active provider, key, or Ollama URL changes
  useEffect(() => {
    let cancelled = false;

    if (requiresApiKey && !activeApiKey.trim()) {
      setModelsByProvider((prev) => ({
        ...prev,
        [activeProvider]: PROVIDER_CATALOG[activeProvider].models,
      }));
      return;
    }

    setModelsLoading(true);
    fetchAvailableModels({
      provider: activeProvider,
      apiKey: activeApiKey,
      ollamaBaseUrl: settings.ollamaBaseUrl,
      cachedOllamaModels: settings.cachedOllamaModels,
      useLocalProxy: settings.useLocalProxy,
    })
      .then((liveModels) => {
        if (cancelled) return;
        setModelsByProvider((prev) => ({
          ...prev,
          [activeProvider]: liveModels,
        }));

        setSettings((prev) => {
          const currentModel = prev.selectedModels[activeProvider];
          const shouldSwitchModel =
            liveModels.length > 0 && (!currentModel || !liveModels.includes(currentModel));
          const shouldUpdateOllamaCache =
            activeProvider === 'ollama' &&
            liveModels.length > 0 &&
            JSON.stringify(prev.cachedOllamaModels) !== JSON.stringify(liveModels);

          if (!shouldSwitchModel && !shouldUpdateOllamaCache) {
            return prev;
          }

          const updated: AppSettings = {
            ...prev,
            ...(shouldUpdateOllamaCache ? { cachedOllamaModels: liveModels } : {}),
            ...(shouldSwitchModel
              ? {
                  selectedModels: {
                    ...prev.selectedModels,
                    [activeProvider]: liveModels[0],
                  },
                }
              : {}),
          };
          saveSettings(updated);
          return updated;
        });
      })
      .finally(() => {
        if (!cancelled) setModelsLoading(false);
      });

    return () => {
      cancelled = true;
    };
  }, [
    activeProvider,
    activeApiKey,
    requiresApiKey,
    settings.ollamaBaseUrl,
    settings.useLocalProxy,
  ]);

  function updateSettings(next: AppSettings) {
    setSettings(next);
    saveSettings(next);
    if (next.cachedOllamaModels.length > 0) {
      setModelsByProvider((prev) => ({
        ...prev,
        ollama: next.cachedOllamaModels,
      }));
    }
  }

  function handleChangeProvider(nextProvider: ProviderId) {
    setActiveProvider(nextProvider);
  }

  function handleChangeModel(nextModel: string) {
    updateSettings({
      ...settings,
      selectedModels: {
        ...settings.selectedModels,
        [activeProvider]: nextModel,
      },
    });
  }

  function handleChangeScope(nextScope: ContextScope) {
    setContextScope(nextScope);
    refreshContext(nextScope);
  }

  async function handleSubmitPrompt(promptText: string) {
    if (requiresApiKey && !activeApiKey.trim()) {
      setSettingsOpen(true);
      return;
    }

    const userMsg: ChatMessage = {
      id: `user-${Date.now()}`,
      role: 'user',
      text: promptText,
    };

    const history: ChatTurn[] = messages
      .filter((m): m is ChatMessage & { role: 'user' | 'assistant' } => m.role !== 'error')
      .map((m) => ({ role: m.role, content: m.text }));

    setMessages((prev) => [...prev, userMsg]);
    setPromptInput('');
    setIsGenerating(true);

    try {
      const latestContext = await readWorkbookContext(contextScope);
      setWorkbookContext(latestContext);

      const plan = await generateProposal({
        provider: activeProvider,
        model: activeModel,
        apiKey: activeApiKey,
        ollamaBaseUrl: settings.ollamaBaseUrl,
        prompt: promptText,
        context: latestContext,
        history,
        useLocalProxy: settings.useLocalProxy,
      });

      const hydratedActions =
        plan.actions.length > 0 ? await hydrateProposalDiffs(plan.actions) : [];

      const proposalId = `prop-${Date.now()}`;
      const assistantMsg: ChatMessage = {
        id: `asst-${Date.now()}`,
        role: 'assistant',
        text: plan.explanation,
        proposal:
          hydratedActions.length > 0
            ? {
                id: proposalId,
                plan: { ...plan, actions: hydratedActions },
                status: 'pending',
              }
            : undefined,
      };

      setMessages((prev) => [...prev, assistantMsg]);
    } catch (error) {
      setMessages((prev) => [
        ...prev,
        {
          id: `err-${Date.now()}`,
          role: 'error',
          text: error instanceof Error ? error.message : 'Unexpected error generating proposal.',
        },
      ]);
    } finally {
      setIsGenerating(false);
    }
  }

  async function handleApproveProposal(proposalId: string) {
    const targetMsg = messages.find((m) => m.proposal?.id === proposalId);
    if (!targetMsg?.proposal) return;

    const { plan } = targetMsg.proposal;
    setMessages((prev) =>
      prev.map((m) =>
        m.proposal?.id === proposalId
          ? { ...m, proposal: { ...m.proposal, status: 'applying', errorMessage: undefined } }
          : m
      )
    );

    try {
      const snapshot = await applyProposal(
        plan.actions,
        plan.summary || `${plan.actions.length} action(s)`
      );
      setLastUndo({ snapshot, proposalMessageId: targetMsg.id });
      setMessages((prev) =>
        prev.map((m) =>
          m.proposal?.id === proposalId
            ? { ...m, proposal: { ...m.proposal, status: 'applied' } }
            : m
        )
      );
      await refreshContext();
    } catch (error) {
      setMessages((prev) =>
        prev.map((m) =>
          m.proposal?.id === proposalId
            ? {
                ...m,
                proposal: {
                  ...m.proposal,
                  status: 'error',
                  errorMessage:
                    error instanceof Error ? error.message : 'Failed to apply changes to Excel.',
                },
              }
            : m
        )
      );
    }
  }

  function handleRejectProposal(proposalId: string) {
    setMessages((prev) =>
      prev.map((m) =>
        m.proposal?.id === proposalId
          ? { ...m, proposal: { ...m.proposal, status: 'rejected' } }
          : m
      )
    );
  }

  async function handleRevertLast() {
    if (!lastUndo || reverting) return;
    setReverting(true);
    try {
      await revertLastChange(lastUndo.snapshot);
      const revertedMsgId = lastUndo.proposalMessageId;
      setLastUndo(null);
      setMessages((prev) =>
        prev.map((m) =>
          m.id === revertedMsgId && m.proposal
            ? { ...m, proposal: { ...m.proposal, status: 'reverted' } }
            : m
        )
      );
      await refreshContext();
    } catch (error) {
      setMessages((prev) => [
        ...prev,
        {
          id: `err-revert-${Date.now()}`,
          role: 'error',
          text: error instanceof Error ? error.message : 'Failed to revert last change.',
        },
      ]);
    } finally {
      setReverting(false);
    }
  }

  return (
    <div className="taskpane-shell flex w-full flex-col overflow-hidden bg-slate-50 text-slate-900">
      <TopHeader
        activeProvider={activeProvider}
        activeModel={activeModel}
        availableModels={modelsByProvider[activeProvider]}
        modelsLoading={modelsLoading}
        hasKeyForProvider={!requiresApiKey || Boolean(activeApiKey.trim())}
        context={workbookContext}
        contextScope={contextScope}
        contextLoading={contextLoading}
        lastUndo={lastUndo?.snapshot ?? null}
        reverting={reverting}
        onChangeProvider={handleChangeProvider}
        onChangeModel={handleChangeModel}
        onRefreshContext={() => refreshContext()}
        onRevertLast={handleRevertLast}
        onOpenSettings={() => setSettingsOpen(true)}
      />

      <ChatPane
        messages={messages}
        promptInput={promptInput}
        isGenerating={isGenerating}
        contextScope={contextScope}
        onChangePrompt={setPromptInput}
        onChangeScope={handleChangeScope}
        onSubmitPrompt={handleSubmitPrompt}
        onApproveProposal={handleApproveProposal}
        onRejectProposal={handleRejectProposal}
        onClearChat={() => setMessages([])}
      />

      <OnboardingModal
        open={onboardingOpen}
        initialSettings={settings}
        onComplete={(nextSettings) => {
          updateSettings(nextSettings);
          setActiveProvider(nextSettings.primaryProvider);
          setOnboardingOpen(false);
        }}
        onSkip={() => {
          updateSettings({ ...settings, onboardingCompleted: true });
          setOnboardingOpen(false);
        }}
      />

      <SettingsModal
        open={settingsOpen}
        settings={settings}
        onSave={(nextSettings) => {
          updateSettings(nextSettings);
          setActiveProvider(nextSettings.primaryProvider);
        }}
        onClose={() => setSettingsOpen(false)}
      />
    </div>
  );
}

export default App;
