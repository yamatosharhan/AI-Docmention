export type DocumentMode = 'docx' | 'pptx';

export type EditorEngineMode = 'canvas' | 'onlyoffice';

export type DocBlockType =
  | 'heading1'
  | 'heading2'
  | 'heading3'
  | 'paragraph'
  | 'bullet_list'
  | 'numbered_list'
  | 'table'
  | 'callout'
  | 'divider';

export interface DocTableData {
  headers: string[];
  rows: string[][];
}

export interface DocBlock {
  id: string;
  type: DocBlockType;
  text?: string;
  items?: string[];
  table?: DocTableData;
  calloutTitle?: string;
  isStreaming?: boolean;
}

export type SlideLayout =
  | 'title'
  | 'title_bullets'
  | 'two_column'
  | 'table_focus'
  | 'metrics'
  | 'closing';

export interface SlideMetric {
  label: string;
  value: string;
  delta?: string;
}

export interface SlideNode {
  id: string;
  index: number;
  layout: SlideLayout;
  title: string;
  subtitle?: string;
  bullets?: string[];
  leftTitle?: string;
  leftBullets?: string[];
  rightTitle?: string;
  rightBullets?: string[];
  table?: DocTableData;
  metrics?: SlideMetric[];
  speakerNotes?: string;
  accentHex?: string;
  isStreaming?: boolean;
}

export interface OfficeDocumentState {
  id: string;
  title: string;
  mode: DocumentMode;
  updatedAt: string;
  wordBlocks: DocBlock[];
  slides: SlideNode[];
  activeSlideIndex: number;
  selectedBlockId: string | null;
  selectionSummary: string | null;
}

export type OfficeOp =
  | { type: 'doc_title'; title: string }
  | { type: 'doc_reset'; mode?: DocumentMode }
  | { type: 'upsert_block'; block: DocBlock; afterBlockId?: string }
  | { type: 'upsert_slide'; slide: SlideNode }
  | { type: 'chat_note'; text: string };

export interface OnlyOfficeBuilderCommand {
  id: string;
  target: DocumentMode;
  method: string;
  script: string;
  summary: string;
  timestamp: string;
}

export type AgentRoleId =
  | 'word-architect'
  | 'slide-designer'
  | 'data-analyst'
  | 'executive-editor';

export interface AgentRole {
  id: AgentRoleId;
  name: string;
  shortLabel: string;
  recommendedMode: DocumentMode;
  description: string;
  systemPrompt: string;
}

export type ModelVariant = 'fast' | 'balanced' | 'deep-reasoning';

export type ProviderTier = 'connected' | 'popular' | 'local_custom';

export type ProviderId =
  | 'opencode'
  | 'github-copilot'
  | 'google-gemini'
  | 'openrouter'
  | 'freellmapi'
  | 'openai'
  | 'anthropic'
  | 'vercel-gateway'
  | 'ollama'
  | 'lm-studio'
  | 'custom-openai';

export type ProviderConnectionStatus =
  | 'ready'
  | 'server_managed'
  | 'needs_key'
  | 'offline';

export interface ProviderConfig {
  id: ProviderId;
  name: string;
  tier: ProviderTier;
  enabled: boolean;
  priority: number;
  baseUrl: string;
  defaultModel: string;
  models: string[];
  requiresKey: boolean;
  serverManagedKey?: boolean;
  supportsStreaming: boolean;
  description: string;
  protocol: 'gemini' | 'openai-compatible' | 'anthropic';
}

export interface ChatAttachment {
  id: string;
  name: string;
  mimeType: string;
  size: number;
  kind: 'docx' | 'pptx' | 'pdf' | 'image' | 'text';
  extractedText?: string;
  previewDataUrl?: string;
}

export interface FailoverEvent {
  fromProviderId: string;
  fromProviderName: string;
  toProviderId: string;
  toProviderName: string;
  reason: string;
  recoveredChars: number;
  timestamp: string;
}

export interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  timestamp: string;
  agentId?: AgentRoleId;
  modelId?: string;
  providerId?: string;
  providerName?: string;
  failoverEvents?: FailoverEvent[];
  appliedOpsCount?: number;
  attachments?: ChatAttachment[];
  error?: string;
}

export interface StreamPayload {
  prompt: string;
  mode: DocumentMode;
  agentId: AgentRoleId;
  variant: ModelVariant;
  selectedProviderId: ProviderId;
  selectedModel: string;
  simulateMidStreamFailover?: boolean;
  simulateFailoverReason?: '429' | 'quota' | 'network';
  documentState: OfficeDocumentState;
  history: Array<{ role: 'user' | 'assistant'; content: string }>;
  attachments: Array<{
    name: string;
    kind: ChatAttachment['kind'];
    mimeType: string;
    extractedText?: string;
    previewDataUrl?: string;
  }>;
  providers: Array<{
    id: ProviderId;
    name: string;
    enabled: boolean;
    priority: number;
    baseUrl: string;
    model: string;
    protocol: ProviderConfig['protocol'];
    apiKey?: string;
    serverManagedKey?: boolean;
  }>;
}
