import { useEffect, useRef } from 'react';
import { AlertTriangle, ArrowRightLeft, CheckCircle2, Sparkles } from 'lucide-react';
import type {
  AgentRoleId,
  ChatAttachment,
  ChatMessage,
  DocumentMode,
  ModelVariant,
  ProviderConfig,
  ProviderId,
} from '../core/types';
import { PromptInputBar } from './PromptInputBar';

interface ChatSidebarProps {
  messages: ChatMessage[];
  prompt: string;
  onPromptChange: (value: string) => void;
  onSubmit: (overridePrompt?: string) => void;
  onStop: () => void;
  isStreaming: boolean;
  activeStreamProvider: string | null;
  mode: DocumentMode;
  agentId: AgentRoleId;
  onAgentChange: (agentId: AgentRoleId) => void;
  providers: ProviderConfig[];
  selectedProviderId: ProviderId;
  selectedModel: string;
  onSelectProviderModel: (providerId: ProviderId, model: string) => void;
  variant: ModelVariant;
  onVariantChange: (variant: ModelVariant) => void;
  attachments: ChatAttachment[];
  onFilesSelected: (files: FileList) => void;
  onRemoveAttachment: (id: string) => void;
  simulateFailover: boolean;
  onToggleSimulateFailover: () => void;
  selectionSummary: string | null;
  onClearSelection: () => void;
  documentCountLabel: string;
}

const STARTER_PROMPTS: Record<DocumentMode, Array<{ label: string; prompt: string }>> = {
  pptx: [
    {
      label: 'Create Q4 Cloud Migration Deck',
      prompt:
        'Create a crisp 5-slide executive presentation on Q4 Cloud Migration & Zero-Trust Readiness, including a KPI metrics slide, two-column architecture comparison, and timeline table.',
    },
    {
      label: 'Add Financial ROI Slide',
      prompt:
        'Append a new table_focus slide breaking down 3-year Cloud TCO savings across Compute, Storage, and Licensing with speaker notes.',
    },
  ],
  docx: [
    {
      label: 'Draft Security Audit Report',
      prompt:
        'Create a structured executive Security & Compliance Audit Report with an executive callout, 3 numbered remediation priorities, and a severity matrix table.',
    },
    {
      label: 'Expand Architecture Section',
      prompt:
        'Add a new heading2 section on Multi-Region Failover SLAs with a 4-row comparison table and executive bullet takeaways.',
    },
  ],
};

export function ChatSidebar({
  messages,
  prompt,
  onPromptChange,
  onSubmit,
  onStop,
  isStreaming,
  activeStreamProvider,
  mode,
  agentId,
  onAgentChange,
  providers,
  selectedProviderId,
  selectedModel,
  onSelectProviderModel,
  variant,
  onVariantChange,
  attachments,
  onFilesSelected,
  onRemoveAttachment,
  simulateFailover,
  onToggleSimulateFailover,
  selectionSummary,
  onClearSelection,
  documentCountLabel,
}: ChatSidebarProps) {
  const scrollRef = useRef<HTMLDivElement | null>(null);
  const enabledCount = providers.filter((p) => p.enabled).length;

  useEffect(() => {
    if (scrollRef.current) {
      scrollRef.current.scrollTop = scrollRef.current.scrollHeight;
    }
  }, [messages, isStreaming]);

  return (
    <aside
      aria-label="AI Chat and Control Sidebar"
      className="flex h-full flex-col border-r border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-950"
    >
      {/* Clean unboxed context strip (Zero-Pill Rule) */}
      <div className="flex items-center justify-between gap-2 border-b border-slate-200 px-4 py-2.5 text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
        <div className="flex items-center gap-2 truncate tabular-nums">
          <span className="font-semibold text-slate-800 dark:text-slate-200">
            {mode === 'docx' ? 'Word Context' : 'Deck Context'}
          </span>
          <span aria-hidden="true">·</span>
          <span>{documentCountLabel}</span>
          <span aria-hidden="true">·</span>
          <span>{enabledCount} providers in chain</span>
        </div>
        {isStreaming && activeStreamProvider && (
          <span className="flex items-center gap-1.5 font-mono text-[11px] font-medium text-blue-700 whitespace-nowrap shrink-0 dark:text-blue-400">
            <span className="h-1.5 w-1.5 rounded-full bg-blue-600 animate-pulse" aria-hidden="true" />
            {activeStreamProvider}
          </span>
        )}
      </div>

      {/* Active Selection Context Banner */}
      {selectionSummary && (
        <div className="flex items-center justify-between gap-2 border-b border-blue-100 bg-blue-50/70 px-4 py-2 text-xs text-blue-900 dark:border-blue-900/50 dark:bg-blue-950/40 dark:text-blue-200">
          <span className="truncate">
            Focused context: <strong className="font-medium">{selectionSummary}</strong>
          </span>
          <button
            type="button"
            onClick={onClearSelection}
            className="text-xs font-medium text-blue-700 hover:underline shrink-0 dark:text-blue-300"
          >
            Clear
          </button>
        </div>
      )}

      {/* Message Timeline */}
      <div ref={scrollRef} className="flex-1 overflow-y-auto px-4 py-4 space-y-5">
        {messages.length === 0 ? (
          <div className="space-y-4 pt-2">
            <div>
              <h2 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
                Ready to author in real time
              </h2>
              <p className="mt-1 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
                Stream structured headings, tables, and 16:9 slides directly into the live Office
                workspace with automatic mid-stream provider failover.
              </p>
            </div>

            <div className="space-y-2">
              <div className="text-xs font-medium text-slate-500 dark:text-slate-400">
                Quick {mode === 'docx' ? 'Document' : 'Presentation'} Workflows
              </div>
              <div className="flex flex-col gap-2">
                {STARTER_PROMPTS[mode].map((item) => (
                  <button
                    key={item.label}
                    type="button"
                    onClick={() => onSubmit(item.prompt)}
                    disabled={isStreaming}
                    className="group flex items-start gap-2.5 rounded-lg border border-slate-200 bg-slate-50/70 p-3 text-left transition-colors hover:border-blue-300 hover:bg-blue-50/40 dark:border-slate-800 dark:bg-slate-900/60 dark:hover:border-blue-700 dark:hover:bg-blue-950/30"
                  >
                    <Sparkles
                      className="mt-0.5 h-4 w-4 shrink-0 text-blue-600 dark:text-blue-400"
                      aria-hidden="true"
                    />
                    <div>
                      <div className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                        {item.label}
                      </div>
                      <div className="mt-0.5 line-clamp-2 text-xs text-slate-500 dark:text-slate-400">
                        {item.prompt}
                      </div>
                    </div>
                  </button>
                ))}
              </div>
            </div>
          </div>
        ) : (
          messages.map((msg) => (
            <div key={msg.id} className="space-y-2">
              {msg.role === 'user' ? (
                <div className="rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2.5 text-sm text-slate-900 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-100">
                  <div className="mb-1 flex items-center gap-2 text-[11px] text-slate-500 dark:text-slate-400">
                    <span className="font-semibold text-slate-700 dark:text-slate-300">You</span>
                    <span aria-hidden="true">·</span>
                    <span className="tabular-nums">
                      {new Date(msg.timestamp).toLocaleTimeString([], {
                        hour: '2-digit',
                        minute: '2-digit',
                      })}
                    </span>
                  </div>
                  <p className="whitespace-pre-wrap leading-relaxed">{msg.content}</p>
                  {msg.attachments && msg.attachments.length > 0 && (
                    <div className="mt-2 flex flex-wrap gap-2 text-xs text-slate-500 dark:text-slate-400">
                      {msg.attachments.map((a) => (
                        <span key={a.id} className="font-mono text-[11px]">
                          [{a.name}]
                        </span>
                      ))}
                    </div>
                  )}
                </div>
              ) : (
                <div className="space-y-2 px-1 text-sm text-slate-800 dark:text-slate-200">
                  <div className="flex flex-wrap items-center gap-2 text-[11px] text-slate-500 dark:text-slate-400">
                    <span className="font-semibold text-slate-900 dark:text-slate-100">
                      {msg.providerName || 'Auto Router'}
                    </span>
                    {msg.modelId && (
                      <>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono">{msg.modelId}</span>
                      </>
                    )}
                    {typeof msg.appliedOpsCount === 'number' && msg.appliedOpsCount > 0 && (
                      <>
                        <span aria-hidden="true">·</span>
                        <span className="inline-flex items-center gap-1 font-medium text-emerald-700 dark:text-emerald-400 tabular-nums">
                          <CheckCircle2 className="h-3 w-3" aria-hidden="true" />
                          {msg.appliedOpsCount} live edits applied
                        </span>
                      </>
                    )}
                  </div>

                  {/* Seamless Mid-Stream Failover Audit */}
                  {msg.failoverEvents && msg.failoverEvents.length > 0 && (
                    <div className="rounded-lg border border-amber-200 bg-amber-50/80 px-3 py-2 text-xs text-amber-900 dark:border-amber-800/60 dark:bg-amber-950/40 dark:text-amber-200">
                      {msg.failoverEvents.map((ev, i) => (
                        <div key={i} className="flex items-start gap-2">
                          <ArrowRightLeft className="mt-0.5 h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                          <div>
                            <div className="font-semibold">
                              Mid-stream failover: {ev.fromProviderName} → {ev.toProviderName}
                            </div>
                            <div className="mt-0.5 text-[11px] opacity-90 tabular-nums">
                              Reason: {ev.reason} · Preserved {ev.recoveredChars} chars seamlessly
                            </div>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  {msg.error ? (
                    <div className="flex items-start gap-2 rounded-lg border border-red-200 bg-red-50 px-3 py-2.5 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-200">
                      <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" aria-hidden="true" />
                      <span>{msg.error}</span>
                    </div>
                  ) : (
                    <p className="whitespace-pre-wrap leading-relaxed text-slate-700 dark:text-slate-300">
                      {msg.content || (isStreaming ? 'Streaming structured edits to Office canvas...' : '')}
                    </p>
                  )}
                </div>
              )}
            </div>
          ))
        )}
      </div>

      <PromptInputBar
        prompt={prompt}
        onPromptChange={onPromptChange}
        onSubmit={() => onSubmit()}
        onStop={onStop}
        isStreaming={isStreaming}
        mode={mode}
        agentId={agentId}
        onAgentChange={onAgentChange}
        providers={providers}
        selectedProviderId={selectedProviderId}
        selectedModel={selectedModel}
        onSelectProviderModel={onSelectProviderModel}
        variant={variant}
        onVariantChange={onVariantChange}
        attachments={attachments}
        onFilesSelected={onFilesSelected}
        onRemoveAttachment={onRemoveAttachment}
        simulateFailover={simulateFailover}
        onToggleSimulateFailover={onToggleSimulateFailover}
      />
    </aside>
  );
}
