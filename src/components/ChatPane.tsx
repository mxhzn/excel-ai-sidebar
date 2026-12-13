import { useEffect, useId, useRef, type FormEvent, type KeyboardEvent } from 'react';
import { Eraser, Send, Sparkles } from 'lucide-react';
import type { ContextScope } from '../types/excel';
import { ProposalCard, type ProposalMessageItem } from './ProposalCard';

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant' | 'error';
  text: string;
  proposal?: ProposalMessageItem;
}

interface ChatPaneProps {
  messages: ChatMessage[];
  promptInput: string;
  isGenerating: boolean;
  contextScope: ContextScope;
  onChangePrompt: (value: string) => void;
  onChangeScope: (scope: ContextScope) => void;
  onSubmitPrompt: (promptText: string) => void;
  onApproveProposal: (proposalId: string) => void;
  onRejectProposal: (proposalId: string) => void;
  onClearChat: () => void;
}

const QUICK_PROMPTS = [
  'Summarize selection',
  'Generate formulas',
  'Clean & format data',
  'Create summary table',
];

export function ChatPane({
  messages,
  promptInput,
  isGenerating,
  contextScope,
  onChangePrompt,
  onChangeScope,
  onSubmitPrompt,
  onApproveProposal,
  onRejectProposal,
  onClearChat,
}: ChatPaneProps) {
  const scrollEndRef = useRef<HTMLDivElement>(null);
  const promptId = useId();

  useEffect(() => {
    scrollEndRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
  }, [messages.length, isGenerating]);

  function handleFormSubmit(e: FormEvent) {
    e.preventDefault();
    const trimmed = promptInput.trim();
    if (!trimmed || isGenerating) return;
    onSubmitPrompt(trimmed);
  }

  function handleKeyDown(e: KeyboardEvent<HTMLTextAreaElement>) {
    // Respect IME composition before treating Enter as submit
    if (e.nativeEvent.isComposing) return;
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      const trimmed = promptInput.trim();
      if (trimmed && !isGenerating) {
        onSubmitPrompt(trimmed);
      }
    }
  }

  return (
    <div className="flex min-h-0 flex-1 flex-col">
      <main className="flex-1 overflow-y-auto px-3 py-3">
        {messages.length === 0 ? (
          <div className="flex h-full flex-col justify-center gap-4 py-4">
            <div className="rounded-xl border border-slate-200 bg-white p-3.5 shadow-2xs">
              <div className="flex items-center gap-2 text-emerald-700">
                <Sparkles className="h-4 w-4 shrink-0" aria-hidden="true" />
                <h2 className="text-xs font-semibold text-slate-900">
                  Ask AI about your spreadsheet
                </h2>
              </div>
              <p className="mt-1.5 text-xs leading-relaxed text-slate-600">
                Select cells or attach the active sheet, then ask to summarize trends, write
                formulas, format tables, or build charts. Every edit shows a preview diff before
                touching your workbook.
              </p>
            </div>

            <div>
              <p className="mb-2 text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                Quick Actions
              </p>
              <div className="flex flex-wrap gap-1.5">
                {QUICK_PROMPTS.map((chip) => (
                  <button
                    key={chip}
                    type="button"
                    disabled={isGenerating}
                    onClick={() => onSubmitPrompt(chip)}
                    className="min-h-[32px] rounded-full border border-slate-200 bg-white px-3 py-1 text-xs font-medium text-slate-700 shadow-2xs hover:border-emerald-300 hover:bg-emerald-50 hover:text-emerald-900 disabled:opacity-50"
                  >
                    {chip}
                  </button>
                ))}
              </div>
            </div>
          </div>
        ) : (
          <div className="flex flex-col gap-3">
            {messages.map((msg) => {
              if (msg.role === 'user') {
                return (
                  <div key={msg.id} className="flex justify-end">
                    <div className="max-w-[88%] rounded-2xl rounded-br-xs bg-emerald-600 px-3 py-2 text-xs leading-relaxed text-white shadow-2xs">
                      <p className="whitespace-pre-wrap break-words">{msg.text}</p>
                    </div>
                  </div>
                );
              }

              if (msg.role === 'error') {
                return (
                  <div
                    key={msg.id}
                    role="alert"
                    className="rounded-xl border border-rose-200 bg-rose-50 px-3 py-2.5 text-xs text-rose-900"
                  >
                    <p className="font-semibold">Request failed</p>
                    <p className="mt-0.5 break-words text-rose-800">{msg.text}</p>
                  </div>
                );
              }

              return (
                <div key={msg.id} className="flex flex-col items-start">
                  <div className="w-full rounded-2xl rounded-bl-xs border border-slate-200 bg-white px-3 py-2.5 text-xs leading-relaxed text-slate-800 shadow-2xs">
                    <p className="whitespace-pre-wrap break-words">{msg.text}</p>
                    {msg.proposal && msg.proposal.plan.actions.length > 0 && (
                      <ProposalCard
                        item={msg.proposal}
                        onApprove={onApproveProposal}
                        onReject={onRejectProposal}
                      />
                    )}
                  </div>
                </div>
              );
            })}

            {isGenerating && (
              <div
                aria-label="Generating proposal"
                className="flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-xs text-slate-600"
              >
                <span className="h-2 w-2 animate-pulse rounded-full bg-emerald-600" />
                <span>Reading sheet &amp; preparing proposal...</span>
              </div>
            )}

            <div ref={scrollEndRef} />
          </div>
        )}
      </main>

      {/* Bottom Sticky Composer */}
      <footer className="shrink-0 border-t border-slate-200 bg-white px-3 py-2.5">
        <form onSubmit={handleFormSubmit} className="flex flex-col gap-2">
          <div className="flex items-center justify-between gap-2">
            <div
              role="group"
              aria-label="Workbook context scope"
              className="inline-flex rounded-lg border border-slate-200 bg-slate-100 p-0.5"
            >
              <button
                type="button"
                aria-pressed={contextScope === 'selection'}
                onClick={() => onChangeScope('selection')}
                className={`min-h-[26px] rounded-md px-2 py-0.5 text-[11px] font-medium transition ${
                  contextScope === 'selection'
                    ? 'bg-white text-slate-900 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Selected Range
              </button>
              <button
                type="button"
                aria-pressed={contextScope === 'sheet'}
                onClick={() => onChangeScope('sheet')}
                className={`min-h-[26px] rounded-md px-2 py-0.5 text-[11px] font-medium transition ${
                  contextScope === 'sheet'
                    ? 'bg-white text-slate-900 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Active Sheet
              </button>
            </div>

            {messages.length > 0 && (
              <button
                type="button"
                onClick={onClearChat}
                className="inline-flex min-h-[26px] items-center gap-1 rounded-md px-2 py-0.5 text-[11px] font-medium text-slate-500 hover:bg-slate-100 hover:text-slate-800"
              >
                <Eraser className="h-3 w-3" aria-hidden="true" />
                Clear
              </button>
            )}
          </div>

          {messages.length > 0 && (
            <div className="flex gap-1.5 overflow-x-auto pb-0.5">
              {QUICK_PROMPTS.map((chip) => (
                <button
                  key={chip}
                  type="button"
                  disabled={isGenerating}
                  onClick={() => onSubmitPrompt(chip)}
                  className="min-h-[26px] shrink-0 rounded-full border border-slate-200 bg-slate-50 px-2.5 py-0.5 text-[11px] font-medium text-slate-700 hover:border-emerald-300 hover:bg-emerald-50 disabled:opacity-50"
                >
                  {chip}
                </button>
              ))}
            </div>
          )}

          <div className="flex items-end gap-1.5">
            <label htmlFor={promptId} className="visually-hidden">
              Prompt for Excel AI Assistant
            </label>
            <textarea
              id={promptId}
              rows={2}
              value={promptInput}
              onChange={(e) => onChangePrompt(e.target.value)}
              onKeyDown={handleKeyDown}
              placeholder="Ask about this sheet or propose edits..."
              enterKeyHint="send"
              className="max-h-28 min-h-[44px] flex-1 resize-y rounded-lg border border-slate-300 bg-slate-50 px-2.5 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:bg-white"
            />
            <button
              type="submit"
              disabled={isGenerating || !promptInput.trim()}
              aria-label="Send prompt"
              className="flex h-[44px] w-[44px] shrink-0 items-center justify-center rounded-lg bg-emerald-600 text-white shadow-xs hover:bg-emerald-700 disabled:cursor-not-allowed disabled:bg-slate-300"
            >
              <Send className="h-4 w-4" aria-hidden="true" />
            </button>
          </div>
        </form>
      </footer>
    </div>
  );
}
