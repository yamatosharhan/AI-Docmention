import { useRef, type ChangeEvent, type KeyboardEvent } from 'react';
import {
  ArrowUp,
  Paperclip,
  ShieldAlert,
  Square,
  X,
} from 'lucide-react';
import { AGENT_ROLES } from '../core/presets';
import type {
  AgentRoleId,
  ChatAttachment,
  DocumentMode,
  ModelVariant,
  ProviderConfig,
  ProviderId,
} from '../core/types';

interface PromptInputBarProps {
  prompt: string;
  onPromptChange: (value: string) => void;
  onSubmit: () => void;
  onStop: () => void;
  isStreaming: boolean;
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
}

export function PromptInputBar({
  prompt,
  onPromptChange,
  onSubmit,
  onStop,
  isStreaming,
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
}: PromptInputBarProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const activeAgent = AGENT_ROLES.find((a) => a.id === agentId) ?? AGENT_ROLES[0];

  const enabledProviders = providers
    .filter((p) => p.enabled)
    .sort((a, b) => a.priority - b.priority);

  const modelValue = `${selectedProviderId}::${selectedModel}`;

  const handleKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      if (!isStreaming && prompt.trim()) {
        onSubmit();
      }
    }
  };

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      onFilesSelected(e.target.files);
      e.target.value = '';
    }
  };

  return (
    <div className="border-t border-slate-200 bg-slate-50 p-3 dark:border-slate-800 dark:bg-slate-950">
      <div className="rounded-xl border border-slate-300 bg-white shadow-xs focus-within:border-blue-600 focus-within:ring-1 focus-within:ring-blue-600/20 dark:border-slate-700 dark:bg-slate-900 dark:focus-within:border-blue-500">
        {/* Attached Reference Files */}
        {attachments.length > 0 && (
          <div className="flex flex-wrap items-center gap-2 border-b border-slate-100 px-3 py-2 text-xs dark:border-slate-800">
            {attachments.map((att) => (
              <div
                key={att.id}
                className="flex items-center gap-1.5 rounded-md border border-slate-200 bg-slate-50 px-2 py-1 text-slate-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <span className="font-mono text-[11px] uppercase text-slate-500 dark:text-slate-400">
                  {att.kind}
                </span>
                <span className="max-w-[140px] truncate font-medium">{att.name}</span>
                <button
                  type="button"
                  onClick={() => onRemoveAttachment(att.id)}
                  aria-label={`Remove attachment ${att.name}`}
                  className="ml-0.5 rounded p-0.5 text-slate-400 hover:bg-slate-200 hover:text-slate-700 dark:hover:bg-slate-700 dark:hover:text-slate-100"
                >
                  <X className="h-3 w-3" aria-hidden="true" />
                </button>
              </div>
            ))}
          </div>
        )}

        {/* Prompt Textarea */}
        <label htmlFor="studio-prompt-input" className="sr-only">
          Prompt for {activeAgent.name}
        </label>
        <textarea
          id="studio-prompt-input"
          rows={3}
          value={prompt}
          onChange={(e) => onPromptChange(e.target.value)}
          onKeyDown={handleKeyDown}
          placeholder={`Instruct ${activeAgent.shortLabel} to build or edit your .${mode} file... (Enter to send, Shift+Enter for newline)`}
          className="block w-full resize-none border-0 bg-transparent px-3.5 pt-3 pb-2 text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none dark:text-slate-100 dark:placeholder:text-slate-500"
        />

        {/* OpenCode-Style Bottom Control Strip */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-100 px-2.5 py-2 dark:border-slate-800">
          <div className="flex flex-wrap items-center gap-1.5">
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".docx,.pptx,.pdf,.txt,.md,.csv,.json,image/*"
              onChange={handleFileChange}
              className="hidden"
              aria-label="Upload attachment files"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              aria-label="Attach reference files"
              title="Attach .docx, .pptx, .pdf, image, or text files"
              className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-slate-50 px-2 text-xs font-medium text-slate-700 hover:bg-slate-100 transition-colors whitespace-nowrap shrink-0 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200 dark:hover:bg-slate-700"
            >
              <Paperclip className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Attach</span>
            </button>

            <label htmlFor="agent-selector" className="sr-only">
              Select AI Agent
            </label>
            <select
              id="agent-selector"
              value={agentId}
              onChange={(e) => onAgentChange(e.target.value as AgentRoleId)}
              className="h-8 max-w-[140px] truncate rounded-md border border-slate-200 bg-white px-2 text-xs font-medium text-slate-700 hover:border-slate-300 focus:outline-none focus:ring-1 focus:ring-blue-500 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              {AGENT_ROLES.map((role) => (
                <option key={role.id} value={role.id}>
                  {role.shortLabel}
                </option>
              ))}
            </select>

            <label htmlFor="model-selector" className="sr-only">
              Select AI Provider and Model
            </label>
            <select
              id="model-selector"
              value={modelValue}
              onChange={(e) => {
                const [prov, ...modParts] = e.target.value.split('::');
                onSelectProviderModel(prov as ProviderId, modParts.join('::'));
              }}
              className="h-8 max-w-[175px] truncate rounded-md border border-slate-200 bg-white px-2 font-mono text-[11px] font-medium text-slate-700 hover:border-slate-300 focus:outline-none focus:ring-1 focus:ring-blue-500 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              {enabledProviders.map((prov) =>
                prov.models.map((mod) => (
                  <option key={`${prov.id}::${mod}`} value={`${prov.id}::${mod}`}>
                    {prov.name} / {mod}
                  </option>
                ))
              )}
            </select>

            <label htmlFor="variant-selector" className="sr-only">
              Select Model Variant
            </label>
            <select
              id="variant-selector"
              value={variant}
              onChange={(e) => onVariantChange(e.target.value as ModelVariant)}
              className="h-8 rounded-md border border-slate-200 bg-white px-2 text-xs font-medium text-slate-700 hover:border-slate-300 focus:outline-none focus:ring-1 focus:ring-blue-500 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              <option value="fast">Fast</option>
              <option value="balanced">Balanced</option>
              <option value="deep-reasoning">Deep</option>
            </select>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={onToggleSimulateFailover}
              aria-pressed={simulateFailover}
              title="Simulate a mid-stream HTTP 429 error on the primary provider to verify seamless failover"
              className={`inline-flex h-8 items-center gap-1 rounded-md border px-2 text-xs font-medium transition-colors whitespace-nowrap shrink-0 ${
                simulateFailover
                  ? 'border-amber-500 bg-amber-50 text-amber-800 dark:border-amber-500/60 dark:bg-amber-950/60 dark:text-amber-300'
                  : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300 dark:hover:bg-slate-700'
              }`}
            >
              <ShieldAlert className="h-3.5 w-3.5" aria-hidden="true" />
              <span>{simulateFailover ? '429 Test On' : 'Test 429'}</span>
            </button>

            {isStreaming ? (
              <button
                type="button"
                onClick={onStop}
                aria-label="Stop generation"
                className="inline-flex h-8 items-center gap-1.5 rounded-md bg-red-600 px-3 text-xs font-medium text-white hover:bg-red-700 transition-colors whitespace-nowrap shrink-0"
              >
                <Square className="h-3 w-3 fill-current" aria-hidden="true" />
                <span>Stop</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={onSubmit}
                disabled={!prompt.trim()}
                aria-label="Send prompt"
                className="inline-flex h-8 items-center gap-1 rounded-md bg-blue-700 px-3 text-xs font-medium text-white hover:bg-blue-800 disabled:opacity-40 transition-colors whitespace-nowrap shrink-0 dark:bg-blue-600 dark:hover:bg-blue-500"
              >
                <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Send</span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
