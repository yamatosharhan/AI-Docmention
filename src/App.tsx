import { useEffect, useRef, useState, type ChangeEvent } from 'react';
import { ArchitectureModal } from './components/ArchitectureModal';
import { ChatSidebar } from './components/ChatSidebar';
import { IntegrationsModal } from './components/IntegrationsModal';
import { OfficeWorkspace } from './components/OfficeWorkspace';
import { TopHeader } from './components/TopHeader';
import { applyOfficeOp, clearStreamingHighlights } from './core/officeBridge';
import { exportToDocxBlob, exportToPptxBlob, importOfficeArchive } from './core/officeFileEngine';
import { AGENT_ROLES, DEFAULT_PROVIDERS, INITIAL_DOCUMENT_STATE } from './core/presets';
import { getKeychainAdapter, getStorageAdapter } from './core/storageAdapter';
import { IncrementalOfficeStreamParser } from './core/streamingParser';
import type {
  AgentRoleId,
  ChatAttachment,
  ChatMessage,
  DocBlock,
  DocBlockType,
  DocumentMode,
  EditorEngineMode,
  FailoverEvent,
  ModelVariant,
  OfficeDocumentState,
  OnlyOfficeBuilderCommand,
  ProviderConfig,
  ProviderId,
  SlideLayout,
  SlideNode,
} from './core/types';

const STORAGE_DOC_KEY = 'aidoc_studio_document_v1';
const STORAGE_PROVIDERS_KEY = 'aidoc_studio_providers_v1';
const STORAGE_THEME_KEY = 'aidoc_studio_theme_v1';

export default function App() {
  const storage = getStorageAdapter();
  const keychain = getKeychainAdapter();

  const [theme, setTheme] = useState<'light' | 'dark'>(() => {
    const saved = storage.getItem(STORAGE_THEME_KEY);
    return saved === 'dark' ? 'dark' : 'light';
  });

  const [documentState, setDocumentState] = useState<OfficeDocumentState>(() => {
    try {
      const saved = storage.getItem(STORAGE_DOC_KEY);
      if (saved) {
        return JSON.parse(saved) as OfficeDocumentState;
      }
    } catch {
      // Ignore corrupted cache
    }
    return INITIAL_DOCUMENT_STATE;
  });

  const [providers, setProviders] = useState<ProviderConfig[]>(() => {
    try {
      const saved = storage.getItem(STORAGE_PROVIDERS_KEY);
      if (saved) {
        return JSON.parse(saved) as ProviderConfig[];
      }
    } catch {
      // Ignore
    }
    return DEFAULT_PROVIDERS;
  });

  const [engineMode, setEngineMode] = useState<EditorEngineMode>('canvas');
  const [agentId, setAgentId] = useState<AgentRoleId>('slide-designer');
  const [selectedProviderId, setSelectedProviderId] = useState<ProviderId>('google-gemini');
  const [selectedModel, setSelectedModel] = useState<string>('gemini-4-hydrogen');
  const [variant, setVariant] = useState<ModelVariant>('balanced');
  const [simulateFailover, setSimulateFailover] = useState(false);

  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [prompt, setPrompt] = useState('');
  const [attachments, setAttachments] = useState<ChatAttachment[]>([]);
  const [isStreaming, setIsStreaming] = useState(false);
  const [activeStreamProvider, setActiveStreamProvider] = useState<string | null>(null);
  const [builderQueue, setBuilderQueue] = useState<OnlyOfficeBuilderCommand[]>([]);

  const [isIntegrationsOpen, setIsIntegrationsOpen] = useState(false);
  const [isArchitectureOpen, setIsArchitectureOpen] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [geminiServerActive, setGeminiServerActive] = useState(true);
  const [mobileTab, setMobileTab] = useState<'chat' | 'workspace'>('chat');
  const [statusNotice, setStatusNotice] = useState<string | null>(null);

  const abortControllerRef = useRef<AbortController | null>(null);
  const importInputRef = useRef<HTMLInputElement | null>(null);
  const docStateRef = useRef(documentState);
  docStateRef.current = documentState;

  useEffect(() => {
    const root = document.documentElement;
    if (theme === 'dark') {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
    storage.setItem(STORAGE_THEME_KEY, theme);
  }, [theme]);

  useEffect(() => {
    storage.setItem(STORAGE_DOC_KEY, JSON.stringify(documentState));
  }, [documentState]);

  useEffect(() => {
    storage.setItem(STORAGE_PROVIDERS_KEY, JSON.stringify(providers));
  }, [providers]);

  useEffect(() => {
    fetch('/api/health')
      .then((r) => r.json())
      .then((data: { geminiConfigured?: boolean }) => {
        if (typeof data.geminiConfigured === 'boolean') {
          setGeminiServerActive(data.geminiConfigured);
        }
      })
      .catch(() => {
        // Ignore transient health check issues
      });
  }, []);

  const handleModeChange = (nextMode: DocumentMode) => {
    setDocumentState((prev) => ({
      ...prev,
      mode: nextMode,
      updatedAt: new Date().toISOString(),
    }));
    const recommendedAgent = AGENT_ROLES.find((a) => a.recommendedMode === nextMode);
    if (recommendedAgent) {
      setAgentId(recommendedAgent.id);
    }
  };

  const handleAgentChange = (nextAgentId: AgentRoleId) => {
    setAgentId(nextAgentId);
    if (nextAgentId === 'word-architect') {
      setDocumentState((prev) => ({ ...prev, mode: 'docx' }));
    } else if (nextAgentId === 'slide-designer') {
      setDocumentState((prev) => ({ ...prev, mode: 'pptx' }));
    }
  };

  const handleFilesSelected = async (fileList: FileList) => {
    const nextAttachments: ChatAttachment[] = [];
    for (const file of Array.from(fileList)) {
      const lower = file.name.toLowerCase();
      const id = `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;

      if (lower.endsWith('.docx') || lower.endsWith('.pptx')) {
        try {
          const parsed = await importOfficeArchive(file);
          nextAttachments.push({
            id,
            name: file.name,
            mimeType: file.type || 'application/octet-stream',
            size: file.size,
            kind: parsed.mode,
            extractedText: parsed.summaryText,
          });
          // Also load into live studio workspace if user opens a native Office file
          setDocumentState((prev) => ({
            ...prev,
            title: parsed.title,
            mode: parsed.mode,
            wordBlocks: parsed.wordBlocks ?? prev.wordBlocks,
            slides: parsed.slides ?? prev.slides,
            activeSlideIndex: 0,
            updatedAt: new Date().toISOString(),
          }));
          setStatusNotice(`Loaded ${file.name} into ${parsed.mode.toUpperCase()} workspace.`);
        } catch (err) {
          setStatusNotice(err instanceof Error ? err.message : `Could not parse ${file.name}`);
        }
      } else if (file.type.startsWith('image/')) {
        const dataUrl = await readFileAsDataUrl(file);
        nextAttachments.push({
          id,
          name: file.name,
          mimeType: file.type,
          size: file.size,
          kind: 'image',
          previewDataUrl: dataUrl,
        });
      } else if (lower.endsWith('.pdf')) {
        nextAttachments.push({
          id,
          name: file.name,
          mimeType: file.type || 'application/pdf',
          size: file.size,
          kind: 'pdf',
          extractedText: `PDF Reference File: ${file.name} (${Math.round(file.size / 1024)} KB)`,
        });
      } else {
        const text = await file.text().catch(() => '');
        nextAttachments.push({
          id,
          name: file.name,
          mimeType: file.type || 'text/plain',
          size: file.size,
          kind: 'text',
          extractedText: text.slice(0, 8000),
        });
      }
    }

    if (nextAttachments.length > 0) {
      setAttachments((prev) => [...prev, ...nextAttachments]);
    }
  };

  const handleImportOfficeFile = async (e: ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      await handleFilesSelected(e.target.files);
      e.target.value = '';
    }
  };

  const handleExport = async () => {
    setIsExporting(true);
    try {
      const current = docStateRef.current;
      const blob =
        current.mode === 'docx'
          ? await exportToDocxBlob(current)
          : await exportToPptxBlob(current);

      const safeTitle = (current.title || 'AI-docmention-Studio')
        .replace(/[^a-z0-9\-_\s]/gi, '')
        .trim()
        .replace(/\s+/g, '_');
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${safeTitle || 'document'}.${current.mode}`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setStatusNotice(`Exported native .${current.mode} file.`);
    } catch (err) {
      setStatusNotice(err instanceof Error ? err.message : 'Export failed.');
    } finally {
      setIsExporting(false);
    }
  };

  const handleStopStream = () => {
    abortControllerRef.current?.abort();
    setIsStreaming(false);
    setActiveStreamProvider(null);
    setDocumentState((prev) => clearStreamingHighlights(prev));
  };

  const handleSendPrompt = async (overridePrompt?: string) => {
    const textToSend = (overridePrompt ?? prompt).trim();
    if (!textToSend || isStreaming) return;

    const userMsgId = `msg-u-${Date.now()}`;
    const assistantMsgId = `msg-a-${Date.now() + 1}`;
    const currentAttachments = [...attachments];

    const userMsg: ChatMessage = {
      id: userMsgId,
      role: 'user',
      content: textToSend,
      timestamp: new Date().toISOString(),
      agentId,
      attachments: currentAttachments,
    };

    const initialAssistantMsg: ChatMessage = {
      id: assistantMsgId,
      role: 'assistant',
      content: '',
      timestamp: new Date().toISOString(),
      agentId,
      modelId: selectedModel,
      providerId: selectedProviderId,
      providerName:
        providers.find((p) => p.id === selectedProviderId)?.name ?? selectedProviderId,
      failoverEvents: [],
      appliedOpsCount: 0,
    };

    setMessages((prev) => [...prev, userMsg, initialAssistantMsg]);
    if (!overridePrompt) setPrompt('');
    setAttachments([]);
    setIsStreaming(true);
    setActiveStreamProvider(
      providers.find((p) => p.id === selectedProviderId)?.name ?? selectedProviderId
    );

    const controller = new AbortController();
    abortControllerRef.current = controller;

    const parser = new IncrementalOfficeStreamParser();
    let accumulatedChat = '';
    let appliedOpsCount = 0;
    const failoverEvents: FailoverEvent[] = [];

    const applyParsedResult = (parsed: { ops: ReturnType<IncrementalOfficeStreamParser['pushChunk']>['ops']; chatChunks: string[] }) => {
      if (parsed.chatChunks.length > 0) {
        accumulatedChat += parsed.chatChunks.join('');
      }

      if (parsed.ops.length > 0) {
        const newCommands: OnlyOfficeBuilderCommand[] = [];
        let working = docStateRef.current;
        for (const op of parsed.ops) {
          if (op.type === 'chat_note') {
            accumulatedChat += `\n${op.text}`;
            continue;
          }
          const { nextState, builderCommand } = applyOfficeOp(working, op);
          working = nextState;
          appliedOpsCount++;
          if (builderCommand) {
            newCommands.push(builderCommand);
          }
        }
        docStateRef.current = working;
        setDocumentState(working);

        if (newCommands.length > 0) {
          setBuilderQueue((prev) => [...newCommands, ...prev].slice(0, 60));
        }
      }

      setMessages((prev) =>
        prev.map((m) =>
          m.id === assistantMsgId
            ? {
                ...m,
                content: accumulatedChat.trimStart(),
                appliedOpsCount,
                failoverEvents: [...failoverEvents],
              }
            : m
        )
      );
    };

    try {
      const response = await fetch('/api/ai/stream', {
        method: 'POST',
        signal: controller.signal,
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          prompt: textToSend,
          mode: docStateRef.current.mode,
          agentId,
          variant,
          selectedProviderId,
          selectedModel,
          simulateMidStreamFailover: simulateFailover,
          simulateFailoverReason: '429',
          documentState: docStateRef.current,
          history: messages.slice(-8).map((m) => ({ role: m.role, content: m.content })),
          attachments: currentAttachments.map((a) => ({
            name: a.name,
            kind: a.kind,
            mimeType: a.mimeType,
            extractedText: a.extractedText,
            previewDataUrl: a.previewDataUrl,
          })),
          providers: providers.map((p) => ({
            id: p.id,
            name: p.name,
            enabled: p.enabled,
            priority: p.priority,
            baseUrl: p.baseUrl,
            model: p.defaultModel,
            protocol: p.protocol,
            serverManagedKey: p.serverManagedKey,
            apiKey: p.serverManagedKey ? undefined : keychain.getSecret(p.id),
          })),
        }),
      });

      if (!response.ok || !response.body) {
        throw new Error(`Stream endpoint failed with HTTP ${response.status}`);
      }

      const reader = response.body.getReader();
      const decoder = new TextDecoder();
      let sseBuffer = '';

      while (true) {
        const { value, done } = await reader.read();
        if (done) break;

        sseBuffer += decoder.decode(value, { stream: true });
        const events = sseBuffer.split(/\r?\n\r?\n/);
        sseBuffer = events.pop() ?? '';

        for (const rawEvent of events) {
          const line = rawEvent
            .split(/\r?\n/)
            .find((l) => l.startsWith('data:'));
          if (!line) continue;

          const payloadStr = line.slice(5).trim();
          if (!payloadStr) continue;

          const event = JSON.parse(payloadStr) as {
            type: string;
            text?: string;
            providerId?: string;
            providerName?: string;
            model?: string;
            message?: string;
            event?: FailoverEvent;
          };

          if (event.type === 'provider_active' && event.providerName) {
            setActiveStreamProvider(event.providerName);
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId
                  ? {
                      ...m,
                      providerId: event.providerId,
                      providerName: event.providerName,
                      modelId: event.model || m.modelId,
                    }
                  : m
              )
            );
          } else if (event.type === 'chunk' && event.text) {
            const parsed = parser.pushChunk(event.text);
            applyParsedResult(parsed);
          } else if (event.type === 'failover' && event.event) {
            failoverEvents.push(event.event);
            setActiveStreamProvider(event.event.toProviderName);
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId
                  ? {
                      ...m,
                      providerId: event.event!.toProviderId,
                      providerName: event.event!.toProviderName,
                      failoverEvents: [...failoverEvents],
                    }
                  : m
              )
            );
          } else if (event.type === 'error') {
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId
                  ? {
                      ...m,
                      error: event.message || 'Upstream streaming error.',
                    }
                  : m
              )
            );
          } else if (event.type === 'done') {
            const flushed = parser.flush();
            applyParsedResult(flushed);
          }
        }
      }
    } catch (err) {
      if ((err as Error).name !== 'AbortError') {
        const msg = err instanceof Error ? err.message : 'Streaming connection failed.';
        setMessages((prev) =>
          prev.map((m) => (m.id === assistantMsgId ? { ...m, error: msg } : m))
        );
      }
    } finally {
      setIsStreaming(false);
      setActiveStreamProvider(null);
      setDocumentState((prev) => clearStreamingHighlights(prev));
    }
  };

  const handleSelectBlock = (block: DocBlock) => {
    const label = block.text?.slice(0, 60) || block.calloutTitle || block.type;
    setDocumentState((prev) => ({
      ...prev,
      selectedBlockId: block.id,
      selectionSummary: `${block.type}: "${label}"`,
    }));
  };

  const handleUpdateBlock = (blockId: string, patch: Partial<DocBlock>) => {
    setDocumentState((prev) => ({
      ...prev,
      wordBlocks: prev.wordBlocks.map((b) => (b.id === blockId ? { ...b, ...patch } : b)),
      updatedAt: new Date().toISOString(),
    }));
  };

  const handleAddBlock = (type: DocBlockType) => {
    const id = `blk-${Date.now()}`;
    const newBlock: DocBlock =
      type === 'table'
        ? {
            id,
            type: 'table',
            table: {
              headers: ['Column A', 'Column B', 'Status'],
              rows: [['Item 1', 'Value 1', 'Active']],
            },
          }
        : type === 'bullet_list'
          ? { id, type: 'bullet_list', items: ['New bullet point'] }
          : type === 'heading2'
            ? { id, type: 'heading2', text: 'New Section Heading' }
            : { id, type: 'paragraph', text: 'Write or refine paragraph content...' };

    setDocumentState((prev) => ({
      ...prev,
      wordBlocks: [...prev.wordBlocks, newBlock],
      selectedBlockId: id,
      updatedAt: new Date().toISOString(),
    }));
  };

  const handleDeleteBlock = (blockId: string) => {
    setDocumentState((prev) => ({
      ...prev,
      wordBlocks: prev.wordBlocks.filter((b) => b.id !== blockId),
      selectedBlockId: prev.selectedBlockId === blockId ? null : prev.selectedBlockId,
      selectionSummary: prev.selectedBlockId === blockId ? null : prev.selectionSummary,
      updatedAt: new Date().toISOString(),
    }));
  };

  const handleUpdateSlide = (index: number, patch: Partial<SlideNode>) => {
    setDocumentState((prev) => ({
      ...prev,
      slides: prev.slides.map((s, i) => (i === index ? { ...s, ...patch } : s)),
      updatedAt: new Date().toISOString(),
    }));
  };

  const handleAddSlide = (layout: SlideLayout = 'title_bullets') => {
    setDocumentState((prev) => {
      const nextIndex = prev.slides.length;
      const newSlide: SlideNode = {
        id: `slide-${Date.now()}`,
        index: nextIndex,
        layout,
        title: `Slide ${nextIndex + 1}`,
        bullets: ['Key strategic takeaway'],
        accentHex: '#1D4ED8',
      };
      return {
        ...prev,
        slides: [...prev.slides, newSlide],
        activeSlideIndex: nextIndex,
        updatedAt: new Date().toISOString(),
      };
    });
  };

  const handleDeleteSlide = (index: number) => {
    setDocumentState((prev) => {
      const remaining = prev.slides
        .filter((_, i) => i !== index)
        .map((s, idx) => ({ ...s, index: idx }));
      return {
        ...prev,
        slides: remaining,
        activeSlideIndex: Math.min(prev.activeSlideIndex, Math.max(0, remaining.length - 1)),
        updatedAt: new Date().toISOString(),
      };
    });
  };

  const docCountLabel =
    documentState.mode === 'docx'
      ? `${documentState.wordBlocks.length} blocks`
      : `${documentState.slides.length} slides`;

  return (
    <div className="flex h-screen flex-col overflow-hidden bg-slate-50 text-slate-900 dark:bg-slate-950 dark:text-slate-100">
      <input
        ref={importInputRef}
        type="file"
        accept=".docx,.pptx"
        onChange={handleImportOfficeFile}
        className="hidden"
        aria-label="Open native Word or PowerPoint file"
      />

      <TopHeader
        mode={documentState.mode}
        onModeChange={handleModeChange}
        onImportClick={() => importInputRef.current?.click()}
        onExportClick={handleExport}
        onOpenIntegrations={() => setIsIntegrationsOpen(true)}
        onOpenArchitecture={() => setIsArchitectureOpen(true)}
        theme={theme}
        onToggleTheme={() => setTheme((t) => (t === 'dark' ? 'light' : 'dark'))}
        isExporting={isExporting}
      />

      {statusNotice && (
        <div className="flex items-center justify-between border-b border-blue-200 bg-blue-50 px-4 py-1.5 text-xs text-blue-900 dark:border-blue-900/50 dark:bg-blue-950/50 dark:text-blue-200">
          <span>{statusNotice}</span>
          <button
            type="button"
            onClick={() => setStatusNotice(null)}
            className="font-medium underline"
          >
            Dismiss
          </button>
        </div>
      )}

      {/* Mobile Adaptive Pane Switcher */}
      <div className="flex lg:hidden border-b border-slate-200 bg-white dark:border-slate-800 dark:bg-slate-950">
        <button
          type="button"
          onClick={() => setMobileTab('chat')}
          className={`flex-1 py-2.5 text-xs font-semibold transition-colors ${
            mobileTab === 'chat'
              ? 'border-b-2 border-blue-600 text-blue-700 dark:text-blue-400'
              : 'text-slate-500 dark:text-slate-400'
          }`}
        >
          AI Studio Chat
        </button>
        <button
          type="button"
          onClick={() => setMobileTab('workspace')}
          className={`flex-1 py-2.5 text-xs font-semibold transition-colors ${
            mobileTab === 'workspace'
              ? 'border-b-2 border-blue-600 text-blue-700 dark:text-blue-400'
              : 'text-slate-500 dark:text-slate-400'
          }`}
        >
          Office Workspace ({documentState.mode.toUpperCase()})
        </button>
      </div>

      {/* Main Responsive Split-Screen Workspace */}
      <main className="grid flex-1 overflow-hidden lg:grid-cols-[430px_1fr]">
        <div className={`${mobileTab === 'chat' ? 'flex' : 'hidden'} lg:flex h-full flex-col overflow-hidden`}>
          <ChatSidebar
            messages={messages}
            prompt={prompt}
            onPromptChange={setPrompt}
            onSubmit={handleSendPrompt}
            onStop={handleStopStream}
            isStreaming={isStreaming}
            activeStreamProvider={activeStreamProvider}
            mode={documentState.mode}
            agentId={agentId}
            onAgentChange={handleAgentChange}
            providers={providers}
            selectedProviderId={selectedProviderId}
            selectedModel={selectedModel}
            onSelectProviderModel={(pid, mod) => {
              setSelectedProviderId(pid);
              setSelectedModel(mod);
            }}
            variant={variant}
            onVariantChange={setVariant}
            attachments={attachments}
            onFilesSelected={handleFilesSelected}
            onRemoveAttachment={(id) =>
              setAttachments((prev) => prev.filter((a) => a.id !== id))
            }
            simulateFailover={simulateFailover}
            onToggleSimulateFailover={() => setSimulateFailover((v) => !v)}
            selectionSummary={documentState.selectionSummary}
            onClearSelection={() =>
              setDocumentState((prev) => ({
                ...prev,
                selectedBlockId: null,
                selectionSummary: null,
              }))
            }
            documentCountLabel={docCountLabel}
          />
        </div>

        <div className={`${mobileTab === 'workspace' ? 'flex' : 'hidden'} lg:flex h-full flex-col overflow-hidden`}>
          <OfficeWorkspace
            documentState={documentState}
            engineMode={engineMode}
            onEngineModeChange={setEngineMode}
            onTitleChange={(title) =>
              setDocumentState((prev) => ({ ...prev, title, updatedAt: new Date().toISOString() }))
            }
            onModeChange={handleModeChange}
            onSelectBlock={handleSelectBlock}
            onUpdateBlock={handleUpdateBlock}
            onAddBlock={handleAddBlock}
            onDeleteBlock={handleDeleteBlock}
            onSelectSlide={(idx) =>
              setDocumentState((prev) => ({ ...prev, activeSlideIndex: idx }))
            }
            onUpdateSlide={handleUpdateSlide}
            onAddSlide={handleAddSlide}
            onDeleteSlide={handleDeleteSlide}
            onExport={handleExport}
            isExporting={isExporting}
            builderQueue={builderQueue}
          />
        </div>
      </main>

      <IntegrationsModal
        isOpen={isIntegrationsOpen}
        onClose={() => setIsIntegrationsOpen(false)}
        providers={providers}
        onUpdateProviders={setProviders}
        geminiServerActive={geminiServerActive}
      />

      <ArchitectureModal
        isOpen={isArchitectureOpen}
        onClose={() => setIsArchitectureOpen(false)}
      />
    </div>
  );
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Failed to read image file'));
    reader.readAsDataURL(file);
  });
}
