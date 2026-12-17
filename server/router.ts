import { GoogleGenAI } from '@google/genai';
import type {
  AgentRoleId,
  FailoverEvent,
  ModelVariant,
  ProviderId,
  StreamPayload,
} from '../src/core/types';
import { AGENT_ROLES } from '../src/core/presets';

export interface ProviderExecutionCandidate {
  id: ProviderId;
  name: string;
  priority: number;
  baseUrl: string;
  model: string;
  protocol: 'gemini' | 'openai-compatible' | 'anthropic';
  apiKey?: string;
  serverManagedKey?: boolean;
}

export interface StreamChunkParams {
  candidate: ProviderExecutionCandidate;
  systemInstruction: string;
  userMessage: string;
  continuationPrefix: string;
  variant: ModelVariant;
  attachments: StreamPayload['attachments'];
  simulateFaultAfterChars?: number;
  faultReason?: '429' | 'quota' | 'network';
  signal?: AbortSignal;
}

export type UpstreamStreamFn = (params: StreamChunkParams) => AsyncIterable<string>;

export interface RouterEmitter {
  onChunk: (text: string, provider: ProviderExecutionCandidate) => void;
  onFailover: (event: FailoverEvent) => void;
  onProviderActive: (provider: ProviderExecutionCandidate) => void;
}

export class ProviderStreamError extends Error {
  readonly statusCode?: number;
  readonly retryable: boolean;

  constructor(message: string, statusCode?: number, retryable = true) {
    super(message);
    this.name = 'ProviderStreamError';
    this.statusCode = statusCode;
    this.retryable = retryable;
  }
}

/**
 * Validates outbound provider URLs to block cloud metadata SSRF vectors while
 * allowing explicit local Ollama / LM Studio runtimes.
 */
export function validateProviderEndpointUrl(
  rawUrl: string,
  providerId: ProviderId
): { ok: true; url: URL } | { ok: false; reason: string } {
  if (rawUrl.startsWith('server://')) {
    return { ok: true, url: new URL('https://generativelanguage.googleapis.com') };
  }
  let parsed: URL;
  try {
    parsed = new URL(rawUrl);
  } catch {
    return { ok: false, reason: 'Invalid provider endpoint URL.' };
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    return { ok: false, reason: 'Only http: and https: protocols are supported.' };
  }

  const host = parsed.hostname.toLowerCase();
  // Always block cloud metadata & link-local IP ranges
  if (
    host === '169.254.169.254' ||
    host === 'metadata.google.internal' ||
    host.startsWith('169.254.')
  ) {
    return { ok: false, reason: 'Blocked metadata endpoint address.' };
  }

  const isLocalHost = host === 'localhost' || host === '127.0.0.1' || host === '::1';
  const allowsLocal = providerId === 'ollama' || providerId === 'lm-studio' || providerId === 'custom-openai';
  if (isLocalHost && !allowsLocal) {
    return { ok: false, reason: `Provider ${providerId} cannot target loopback endpoints.` };
  }

  // Require HTTPS for non-local remote providers
  if (!isLocalHost && parsed.protocol !== 'https:') {
    return { ok: false, reason: 'Remote providers require HTTPS endpoints.' };
  }

  return { ok: true, url: parsed };
}

/**
 * Builds the priority-ordered execution chain starting with the user's selected
 * provider, followed by all other enabled & configured providers sorted by priority.
 */
export function buildProviderFallbackChain(
  payload: Pick<StreamPayload, 'selectedProviderId' | 'selectedModel' | 'providers'>
): ProviderExecutionCandidate[] {
  const mapped: ProviderExecutionCandidate[] = payload.providers
    .filter((p) => p.enabled)
    .filter((p) => {
      if (p.id === 'google-gemini' || p.serverManagedKey) return true;
      if (p.id === 'freellmapi' || p.id === 'ollama' || p.id === 'lm-studio') return true;
      return Boolean(p.apiKey && p.apiKey.trim().length > 0);
    })
    .map((p) => ({
      id: p.id,
      name: p.name,
      priority: p.priority,
      baseUrl: p.baseUrl,
      model: p.id === payload.selectedProviderId && payload.selectedModel ? payload.selectedModel : p.model,
      protocol: p.protocol,
      apiKey: p.apiKey,
      serverManagedKey: p.serverManagedKey,
    }));

  const selected = mapped.find((p) => p.id === payload.selectedProviderId);
  const rest = mapped
    .filter((p) => p.id !== payload.selectedProviderId)
    .sort((a, b) => a.priority - b.priority);

  const chain = selected ? [selected, ...rest] : rest;

  // Ensure a fast Gemini Flash Lite failover hop immediately follows Google Gemini
  // so Free-Tier 429s or mid-stream fault tests recover seamlessly without stalling.
  const geminiIdx = chain.findIndex((p) => p.id === 'google-gemini');
  if (geminiIdx !== -1) {
    const geminiPrimary = chain[geminiIdx];
    const hasFlashLite = chain.some(
      (p, idx) => idx !== geminiIdx && p.id === 'google-gemini'
    );
    if (!hasFlashLite) {
      chain.splice(geminiIdx + 1, 0, {
        ...geminiPrimary,
        model:
          geminiPrimary.model === 'gemini-4-hydrogen'
            ? 'gemini-3.5-flash-lite'
            : 'gemini-4-hydrogen',
        name: 'Google (Gemini Flash Lite Failover)',
      });
    }
  }

  return chain;
}

/**
 * Constructs the system prompt + stateful document context so every provider
 * (including mid-stream failover providers) understands exact Word/PPTX structure.
 */
export function buildStatefulSystemInstruction(payload: StreamPayload): string {
  const role = AGENT_ROLES.find((r) => r.id === payload.agentId) ?? AGENT_ROLES[0];
  const doc = payload.documentState;

  const docSnapshot =
    doc.mode === 'docx'
      ? JSON.stringify({
          mode: 'docx',
          title: doc.title,
          selectedBlockId: doc.selectedBlockId,
          selectionSummary: doc.selectionSummary,
          blocks: doc.wordBlocks.slice(0, 20).map((b) => ({
            id: b.id,
            type: b.type,
            text: b.text?.slice(0, 240),
            itemsCount: b.items?.length,
            hasTable: Boolean(b.table),
          })),
        })
      : JSON.stringify({
          mode: 'pptx',
          title: doc.title,
          activeSlideIndex: doc.activeSlideIndex,
          slides: doc.slides.slice(0, 15).map((s) => ({
            id: s.id,
            index: s.index,
            layout: s.layout,
            title: s.title,
            bulletsCount: s.bullets?.length,
          })),
        });

  const variantGuidance =
    payload.variant === 'fast'
      ? 'Keep content concise, scannable, and high-velocity.'
      : payload.variant === 'deep-reasoning'
        ? 'Provide thorough executive depth, multi-dimensional data tables, and comprehensive speaker notes.'
        : 'Balance clarity, visual hierarchy, and executive precision.';

  return [
    role.systemPrompt,
    variantGuidance,
    `Current Workspace Mode: ${doc.mode.toUpperCase()} (${doc.mode === 'docx' ? 'Microsoft Word Document' : 'Microsoft PowerPoint Deck'}).`,
    `Active Document Context JSON: ${docSnapshot}`,
    '',
    'STREAMING OUTPUT PROTOCOL (CRITICAL):',
    'To dynamically build or edit the live Office document in real time while streaming, emit single-line JSON directives wrapped in <<<OP ... >>> tags interleaved with brief human explanations.',
    'Each <<<OP {...} >>> tag MUST contain valid single-line JSON on one line. Supported directives:',
    '1. Set title: <<<OP {"op":"doc_title","title":"Document Title"} >>>',
    '2. Clear/reset current mode when creating a brand-new document or deck: <<<OP {"op":"doc_reset","mode":"' + doc.mode + '"} >>>',
    doc.mode === 'docx'
      ? '3. Upsert Word block: <<<OP {"op":"upsert_block","block":{"id":"blk-1","type":"heading1|heading2|heading3|paragraph|bullet_list|numbered_list|table|callout","text":"...","items":["..."],"calloutTitle":"...","table":{"headers":["Col A","Col B"],"rows":[["v1","v2"]]}}} >>>'
      : '3. Upsert PowerPoint slide (index 0-based): <<<OP {"op":"upsert_slide","slide":{"id":"slide-1","index":0,"layout":"title|title_bullets|two_column|table_focus|metrics|closing","title":"...","subtitle":"...","bullets":["..."],"leftTitle":"...","leftBullets":["..."],"rightTitle":"...","rightBullets":["..."],"metrics":[{"label":"Metric","value":"99%","delta":"+4%"}],"table":{"headers":["A","B"],"rows":[["1","2"]]},"speakerNotes":"..."}} >>>',
    'Emit each section/slide immediately as its own <<<OP {...} >>> line so the user watches the document build progressively. After all ops, conclude with a short 2-sentence summary in plain prose.',
  ].join('\n');
}

/**
 * Runs the Stateful Auto Router with zero-interruption mid-stream failover.
 */
export async function executeStatefulAutoRouter(
  payload: StreamPayload,
  emitter: RouterEmitter,
  streamFn: UpstreamStreamFn = executeUpstreamProviderStream,
  signal?: AbortSignal
): Promise<{
  provider: ProviderExecutionCandidate;
  accumulatedContent: string;
  failoverEvents: FailoverEvent[];
}> {
  const chain = buildProviderFallbackChain(payload);
  if (chain.length === 0) {
    throw new ProviderStreamError(
      'No active AI provider is configured. Enable a provider in Integrations or verify server Gemini configuration.',
      400,
      false
    );
  }

  const systemInstruction = buildStatefulSystemInstruction(payload);
  const historySummary = payload.history
    .slice(-6)
    .map((h) => `${h.role.toUpperCase()}: ${h.content}`)
    .join('\n');

  const attachmentContext = payload.attachments
    .filter((a) => a.extractedText)
    .map((a) => `[Attached ${a.kind.toUpperCase()}: ${a.name}]\n${a.extractedText?.slice(0, 4000)}`)
    .join('\n\n');

  const baseUserMessage = [
    historySummary ? `Conversation History:\n${historySummary}\n` : '',
    attachmentContext ? `Reference Attachments:\n${attachmentContext}\n` : '',
    `User Request: ${payload.prompt}`,
  ]
    .filter(Boolean)
    .join('\n');

  let accumulatedContent = '';
  const failoverEvents: FailoverEvent[] = [];
  let lastError: Error | null = null;

  for (let i = 0; i < chain.length; i++) {
    const candidate = chain[i];
    emitter.onProviderActive(candidate);

    const isFaultTarget = Boolean(payload.simulateMidStreamFailover && i === 0 && chain.length > 1);
    const continuationUserMessage =
      accumulatedContent.length > 0
        ? [
            baseUserMessage,
            '',
            'SEAMLESS FAILOVER CONTINUATION CONTEXT:',
            'The previous provider interrupted mid-stream after generating the partial output below.',
            'Continue seamlessly from where it stopped. Do NOT repeat already-completed <<<OP ...>>> directives; emit ONLY the remaining directives and final summary.',
            '--- ALREADY GENERATED ---',
            accumulatedContent,
            '--- CONTINUE FROM HERE ---',
          ].join('\n')
        : baseUserMessage;

    try {
      const iterable = streamFn({
        candidate,
        systemInstruction,
        userMessage: continuationUserMessage,
        continuationPrefix: accumulatedContent,
        variant: payload.variant,
        attachments: payload.attachments,
        simulateFaultAfterChars: isFaultTarget ? 140 : undefined,
        faultReason: payload.simulateFailoverReason ?? '429',
        signal,
      });

      for await (const chunk of iterable) {
        if (!chunk) continue;
        accumulatedContent += chunk;
        emitter.onChunk(chunk, candidate);
      }

      return { provider: candidate, accumulatedContent, failoverEvents };
    } catch (err) {
      const errorObj = err instanceof Error ? err : new Error(String(err));
      lastError = errorObj;

      if (signal?.aborted) {
        throw errorObj;
      }

      const nextCandidate = chain[i + 1];
      if (!nextCandidate) {
        break;
      }

      const failoverEvent: FailoverEvent = {
        fromProviderId: candidate.id,
        fromProviderName: candidate.name,
        toProviderId: nextCandidate.id,
        toProviderName: nextCandidate.name,
        reason: errorObj.message,
        recoveredChars: accumulatedContent.length,
        timestamp: new Date().toISOString(),
      };
      failoverEvents.push(failoverEvent);
      emitter.onFailover(failoverEvent);
    }
  }

  throw lastError ?? new ProviderStreamError('All providers in the failover chain failed.', 502, false);
}

/**
 * Real upstream provider streaming dispatcher (Google Gemini via @google/genai Interactions API,
 * OpenAI-Compatible Chat Completions SSE, and Anthropic Messages SSE).
 */
export async function* executeUpstreamProviderStream(
  params: StreamChunkParams
): AsyncIterable<string> {
  const { candidate, systemInstruction, userMessage, variant, attachments, simulateFaultAfterChars, faultReason, signal } =
    params;

  const urlCheck = validateProviderEndpointUrl(candidate.baseUrl, candidate.id);
  if (!urlCheck.ok) {
    throw new ProviderStreamError(urlCheck.reason, 400, false);
  }

  let emittedChars = 0;
  const checkFault = () => {
    if (simulateFaultAfterChars !== undefined && emittedChars >= simulateFaultAfterChars) {
      const reasonText =
        faultReason === 'quota'
          ? 'HTTP 402 Quota Exhausted mid-stream'
          : faultReason === 'network'
            ? 'ERR_STREAM_RESET Upstream socket dropped mid-stream'
            : 'HTTP 429 Too Many Requests (Rate Limit mid-stream)';
      throw new ProviderStreamError(reasonText, faultReason === 'quota' ? 402 : 429, true);
    }
  };

  if (candidate.protocol === 'gemini') {
    const apiKey = process.env.GEMINI_API_KEY;
    if (!apiKey) {
      throw new ProviderStreamError(
        'Server GEMINI_API_KEY is not configured in environment secrets.',
        500,
        true
      );
    }

    const ai = new GoogleGenAI({
      apiKey,
      httpOptions: {
        timeout: 9000,
        headers: { 'User-Agent': 'aistudio-build' },
      },
    });

    const imageBlocks = attachments
      .filter((a) => a.kind === 'image' && a.previewDataUrl?.includes(','))
      .map((a) => {
        const base64 = a.previewDataUrl!.split(',')[1] || '';
        return {
          type: 'image' as const,
          mime_type: a.mimeType || 'image/png',
          data: base64,
        };
      });

    const input =
      imageBlocks.length > 0
        ? [...imageBlocks, { type: 'text' as const, text: userMessage }]
        : userMessage;

    const thinkingLevel =
      candidate.model === 'gemini-3.5-flash-lite'
        ? variant === 'fast'
          ? 'minimal'
          : 'low'
        : variant === 'fast'
          ? 'low'
          : variant === 'deep-reasoning'
            ? 'high'
            : 'medium';

    const openTimeoutMs = 5000;
    const stream = await Promise.race([
      ai.interactions.create({
        model: candidate.model || 'gemini-4-hydrogen',
        input,
        system_instruction: systemInstruction,
        generation_config: { thinking_level: thinkingLevel },
        stream: true,
        store: false,
      }),
      new Promise<never>((_, reject) =>
        setTimeout(
          () =>
            reject(
              new ProviderStreamError(
                `HTTP 429 / Upstream timeout after ${openTimeoutMs}ms on ${candidate.model}`,
                429,
                true
              )
            ),
          openTimeoutMs
        )
      ),
    ]);

    for await (const event of stream) {
      if (signal?.aborted) break;
      if (event.event_type === 'step.delta' && event.delta?.type === 'text' && event.delta.text) {
        emittedChars += event.delta.text.length;
        yield event.delta.text;
        checkFault();
      }
    }
    return;
  }

  if (candidate.protocol === 'anthropic') {
    const endpoint = `${urlCheck.url.origin}${urlCheck.url.pathname.replace(/\/$/, '')}/messages`;
    const timeoutSignal = AbortSignal.timeout(7000);
    const combinedSignal = signal ? AbortSignal.any([signal, timeoutSignal]) : timeoutSignal;
    const res = await fetch(endpoint, {
      method: 'POST',
      signal: combinedSignal,
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': candidate.apiKey || '',
        'anthropic-version': '2023-06-01',
      },
      body: JSON.stringify({
        model: candidate.model,
        max_tokens: 4096,
        system: systemInstruction,
        stream: true,
        messages: [{ role: 'user', content: userMessage }],
      }),
    });

    if (!res.ok || !res.body) {
      const errText = await res.text().catch(() => res.statusText);
      throw new ProviderStreamError(
        `HTTP ${res.status}: ${errText.slice(0, 180)}`,
        res.status,
        true
      );
    }

    for await (const dataLine of readSseLines(res.body)) {
      if (dataLine === '[DONE]') break;
      try {
        const parsed = JSON.parse(dataLine) as {
          type?: string;
          delta?: { type?: string; text?: string };
        };
        if (parsed.type === 'content_block_delta' && parsed.delta?.text) {
          emittedChars += parsed.delta.text.length;
          yield parsed.delta.text;
          checkFault();
        }
      } catch {
        // Ignore partial SSE JSON
      }
    }
    return;
  }

  // OpenAI-compatible protocol (OpenCode, Copilot, OpenRouter, FreeLLMAPI, OpenAI, Vercel Gateway, Ollama, LM Studio, Custom)
  const cleanBase = `${urlCheck.url.origin}${urlCheck.url.pathname.replace(/\/$/, '')}`;
  const endpoint = cleanBase.endsWith('/chat/completions')
    ? cleanBase
    : `${cleanBase}/chat/completions`;

  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };
  if (candidate.apiKey) {
    headers.Authorization = `Bearer ${candidate.apiKey}`;
  }

  const openAiTimeout = AbortSignal.timeout(7000);
  const openAiSignal = signal ? AbortSignal.any([signal, openAiTimeout]) : openAiTimeout;
  const res = await fetch(endpoint, {
    method: 'POST',
    signal: openAiSignal,
    headers,
    body: JSON.stringify({
      model: candidate.model,
      stream: true,
      messages: [
        { role: 'system', content: systemInstruction },
        { role: 'user', content: userMessage },
      ],
    }),
  });

  if (!res.ok || !res.body) {
    const errText = await res.text().catch(() => res.statusText);
    throw new ProviderStreamError(
      `HTTP ${res.status}: ${errText.slice(0, 180)}`,
      res.status,
      true
    );
  }

  for await (const dataLine of readSseLines(res.body)) {
    if (dataLine === '[DONE]') break;
    try {
      const parsed = JSON.parse(dataLine) as {
        choices?: Array<{ delta?: { content?: string } }>;
      };
      const text = parsed.choices?.[0]?.delta?.content;
      if (text) {
        emittedChars += text.length;
        yield text;
        checkFault();
      }
    } catch {
      // Ignore keepalive or partial chunks
    }
  }
}

async function* readSseLines(body: ReadableStream<Uint8Array>): AsyncIterable<string> {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });

      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() ?? '';

      for (const line of lines) {
        const trimmed = line.trim();
        if (trimmed.startsWith('data:')) {
          yield trimmed.slice(5).trim();
        }
      }
    }
  } finally {
    reader.releaseLock();
  }
}
