import test from 'node:test';
import assert from 'node:assert/strict';
import {
  buildProviderFallbackChain,
  executeStatefulAutoRouter,
  ProviderStreamError,
  validateProviderEndpointUrl,
  type StreamChunkParams,
} from './router';
import { INITIAL_DOCUMENT_STATE } from '../src/core/presets';
import type { FailoverEvent, StreamPayload } from '../src/core/types';

function createBasePayload(): StreamPayload {
  return {
    prompt: 'Create a 3-slide executive summary',
    mode: 'pptx',
    agentId: 'slide-designer',
    variant: 'balanced',
    selectedProviderId: 'openrouter',
    selectedModel: 'anthropic/claude-3.7-sonnet',
    documentState: INITIAL_DOCUMENT_STATE,
    history: [],
    attachments: [],
    providers: [
      {
        id: 'openrouter',
        name: 'OpenRouter',
        enabled: true,
        priority: 1,
        baseUrl: 'https://openrouter.ai/api/v1',
        model: 'anthropic/claude-3.7-sonnet',
        protocol: 'openai-compatible',
        apiKey: 'test-or-key',
      },
      {
        id: 'google-gemini',
        name: 'Google (Gemini)',
        enabled: true,
        priority: 2,
        baseUrl: 'server://gemini-interactions',
        model: 'gemini-4-hydrogen',
        protocol: 'gemini',
        serverManagedKey: true,
      },
    ],
  };
}

test('validateProviderEndpointUrl blocks metadata IPs and allows local Ollama', () => {
  const blocked = validateProviderEndpointUrl('http://169.254.169.254/latest/meta-data', 'custom-openai');
  assert.equal(blocked.ok, false);

  const blockedLoopback = validateProviderEndpointUrl('http://localhost:8080/v1', 'openai');
  assert.equal(blockedLoopback.ok, false);

  const allowedOllama = validateProviderEndpointUrl('http://localhost:11434/v1', 'ollama');
  assert.equal(allowedOllama.ok, true);
});

test('executeStatefulAutoRouter recovers seamlessly from mid-stream 429 with continuation context', async () => {
  const payload = createBasePayload();
  const chain = buildProviderFallbackChain(payload);
  assert.equal(chain[0].id, 'openrouter');
  assert.equal(chain[1].id, 'google-gemini');

  const receivedChunks: string[] = [];
  const failovers: FailoverEvent[] = [];
  const seenPromptsByProvider: Record<string, string> = {};

  async function* mockStream(params: StreamChunkParams): AsyncIterable<string> {
    seenPromptsByProvider[params.candidate.id] = params.userMessage;

    if (params.candidate.id === 'openrouter') {
      yield '<<<OP {"op":"doc_title","title":"Resilient Deck"} >>>\n';
      yield '<<<OP {"op":"upsert_slide","slide":{"id":"s1","index":0,"layout":"title","title":"Resilient Deck"}} >>>\n';
      throw new ProviderStreamError('HTTP 429 Rate Limit mid-stream', 429, true);
    }

    // Secondary provider receives already-generated content and finishes cleanly
    yield '<<<OP {"op":"upsert_slide","slide":{"id":"s2","index":1,"layout":"closing","title":"Next Steps"}} >>>\nCompleted via failover.';
  }

  const result = await executeStatefulAutoRouter(
    payload,
    {
      onChunk: (text) => receivedChunks.push(text),
      onFailover: (ev) => failovers.push(ev),
      onProviderActive: () => {},
    },
    mockStream
  );

  assert.equal(failovers.length, 1);
  assert.equal(failovers[0].fromProviderId, 'openrouter');
  assert.equal(failovers[0].toProviderId, 'google-gemini');
  assert.match(failovers[0].reason, /429/);
  assert.ok(failovers[0].recoveredChars > 50);

  // Verify secondary provider received continuation context containing first slide
  assert.match(seenPromptsByProvider['google-gemini'], /SEAMLESS FAILOVER CONTINUATION CONTEXT/);
  assert.match(seenPromptsByProvider['google-gemini'], /Resilient Deck/);

  assert.equal(result.provider.id, 'google-gemini');
  assert.match(result.accumulatedContent, /Completed via failover\./);
});
