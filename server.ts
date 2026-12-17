import 'dotenv/config';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import express, { type Request, type Response } from 'express';
import {
  executeStatefulAutoRouter,
  validateProviderEndpointUrl,
} from './server/router';
import type { ProviderId, StreamPayload } from './src/core/types';

const PORT = Number(process.env.PORT || 3000);
const IS_PROD = process.env.NODE_ENV === 'production';

async function startServer() {
  const app = express();
  app.set('trust proxy', 1);
  app.use(express.json({ limit: '15mb' }));

  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({
      ok: true,
      service: 'AI-docmention-Studio',
      geminiConfigured: Boolean(process.env.GEMINI_API_KEY),
      onlyofficeUrl: process.env.ONLYOFFICE_SERVER_URL || null,
      timestamp: new Date().toISOString(),
    });
  });

  app.post('/api/ai/stream', async (req: Request, res: Response) => {
    const payload = req.body as Partial<StreamPayload> | undefined;
    if (!payload || typeof payload.prompt !== 'string' || !payload.prompt.trim()) {
      res.status(400).json({ error: 'Prompt is required.' });
      return;
    }

    res.setHeader('Content-Type', 'text/event-stream; charset=utf-8');
    res.setHeader('Cache-Control', 'no-cache, no-transform');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders?.();

    const abortController = new AbortController();
    res.on('close', () => {
      if (!res.writableEnded) {
        abortController.abort();
      }
    });

    const writeEvent = (event: Record<string, unknown>) => {
      if (res.writableEnded) return;
      res.write(`data: ${JSON.stringify(event)}\n\n`);
    };

    try {
      const normalizedPayload: StreamPayload = {
        prompt: payload.prompt.trim(),
        mode: payload.mode === 'docx' ? 'docx' : 'pptx',
        agentId: payload.agentId ?? 'word-architect',
        variant: payload.variant ?? 'balanced',
        selectedProviderId: payload.selectedProviderId ?? 'google-gemini',
        selectedModel: payload.selectedModel ?? 'gemini-4-hydrogen',
        simulateMidStreamFailover: Boolean(payload.simulateMidStreamFailover),
        simulateFailoverReason: payload.simulateFailoverReason ?? '429',
        documentState: payload.documentState ?? {
          id: 'doc-default',
          title: 'Untitled Document',
          mode: payload.mode === 'docx' ? 'docx' : 'pptx',
          updatedAt: new Date().toISOString(),
          wordBlocks: [],
          slides: [],
          activeSlideIndex: 0,
          selectedBlockId: null,
          selectionSummary: null,
        },
        history: Array.isArray(payload.history) ? payload.history : [],
        attachments: Array.isArray(payload.attachments) ? payload.attachments : [],
        providers: Array.isArray(payload.providers) ? payload.providers : [],
      };

      const result = await executeStatefulAutoRouter(
        normalizedPayload,
        {
          onProviderActive: (provider) => {
            writeEvent({
              type: 'provider_active',
              providerId: provider.id,
              providerName: provider.name,
              model: provider.model,
            });
          },
          onChunk: (text, provider) => {
            writeEvent({
              type: 'chunk',
              text,
              providerId: provider.id,
              providerName: provider.name,
              model: provider.model,
            });
          },
          onFailover: (event) => {
            writeEvent({
              type: 'failover',
              event,
            });
          },
        },
        undefined,
        abortController.signal
      );

      writeEvent({
        type: 'done',
        providerId: result.provider.id,
        providerName: result.provider.name,
        model: result.provider.model,
        failoverCount: result.failoverEvents.length,
      });
    } catch (err) {
      const message = err instanceof Error ? err.message : 'Streaming route failed.';
      writeEvent({
        type: 'error',
        message,
      });
    } finally {
      if (!res.writableEnded) {
        res.end();
      }
    }
  });

  app.post('/api/providers/test', async (req: Request, res: Response) => {
    const body = req.body as {
      providerId?: ProviderId;
      baseUrl?: string;
      apiKey?: string;
      protocol?: string;
    };

    const providerId = body.providerId ?? 'custom-openai';
    if (providerId === 'google-gemini') {
      const configured = Boolean(process.env.GEMINI_API_KEY);
      res.json({
        ok: configured,
        message: configured
          ? 'Server GEMINI_API_KEY is active and ready for Interactions streaming.'
          : 'GEMINI_API_KEY is not configured in server secrets.',
      });
      return;
    }

    const baseUrl = body.baseUrl ?? '';
    const check = validateProviderEndpointUrl(baseUrl, providerId);
    if (!check.ok) {
      res.status(400).json({ ok: false, message: check.reason });
      return;
    }

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 4500);

    try {
      const cleanBase = `${check.url.origin}${check.url.pathname.replace(/\/$/, '')}`;
      const modelsUrl = body.protocol === 'anthropic' ? `${cleanBase}/models` : `${cleanBase}/models`;
      const headers: Record<string, string> = {};
      if (body.apiKey) {
        if (body.protocol === 'anthropic') {
          headers['x-api-key'] = body.apiKey;
          headers['anthropic-version'] = '2023-06-01';
        } else {
          headers.Authorization = `Bearer ${body.apiKey}`;
        }
      }

      const upstream = await fetch(modelsUrl, {
        method: 'GET',
        headers,
        signal: controller.signal,
      });

      if (upstream.ok) {
        res.json({ ok: true, message: `Connected (HTTP ${upstream.status}).` });
      } else {
        res.json({
          ok: false,
          message: `Endpoint reachable but returned HTTP ${upstream.status}. Verify credentials or model path.`,
        });
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Connection timed out';
      res.json({
        ok: false,
        message: `Offline or unreachable (${msg}). Built-in Studio Canvas remains active.`,
      });
    } finally {
      clearTimeout(timer);
    }
  });

  app.get('/api/onlyoffice/config', async (req: Request, res: Response) => {
    const mode = req.query.mode === 'docx' ? 'docx' : 'pptx';
    const title = typeof req.query.title === 'string' && req.query.title.trim() ? req.query.title.trim() : 'AI Document';
    const docId = typeof req.query.docId === 'string' && req.query.docId.trim() ? req.query.docId.trim() : 'doc-1';
    const customServerUrl =
      typeof req.query.serverUrl === 'string' && req.query.serverUrl.trim()
        ? req.query.serverUrl.trim().replace(/\/$/, '')
        : (process.env.ONLYOFFICE_SERVER_URL || '').replace(/\/$/, '');

    if (!customServerUrl) {
      res.json({
        available: false,
        reason: 'ONLYOFFICE_SERVER_URL is not configured. Start docker-compose.yml or set server URL in the ONLYOFFICE toolbar.',
      });
      return;
    }

    const urlCheck = validateProviderEndpointUrl(customServerUrl, 'custom-openai');
    if (!urlCheck.ok) {
      res.json({ available: false, reason: urlCheck.reason });
      return;
    }

    let reachable = false;
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 2000);
    try {
      const health = await fetch(`${customServerUrl}/healthcheck`, { signal: controller.signal });
      reachable = health.ok;
    } catch {
      reachable = false;
    } finally {
      clearTimeout(timer);
    }

    const appBase = (process.env.APP_URL || `http://localhost:${PORT}`).replace(/\/$/, '');
    const config: Record<string, unknown> = {
      documentType: mode === 'docx' ? 'word' : 'slide',
      document: {
        fileType: mode,
        key: `${docId}-${mode}-${Date.now()}`,
        title: `${title}.${mode}`,
        url: `${appBase}/api/onlyoffice/sample?mode=${mode}`,
      },
      editorConfig: {
        mode: 'edit',
        lang: 'en',
        customization: {
          autosave: true,
          compactHeader: true,
          forcesave: true,
          toolbarNoTabs: false,
        },
      },
    };

    const jwtSecret = process.env.ONLYOFFICE_JWT_SECRET;
    if (jwtSecret) {
      config.token = signHs256Jwt(config, jwtSecret);
    }

    res.json({
      available: reachable,
      serverUrl: customServerUrl,
      config,
      reason: reachable
        ? 'ONLYOFFICE Document Server online.'
        : `ONLYOFFICE Document Server at ${customServerUrl} did not respond to /healthcheck. Using interactive fallback canvas.`,
    });
  });

  app.post('/api/onlyoffice/callback', (_req: Request, res: Response) => {
    res.json({ error: 0 });
  });

  if (!IS_PROD) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req: Request, res: Response) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build output not found. Run npm run build.');
      }
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`AI-docmention-Studio listening on http://0.0.0.0:${PORT}`);
  });
}

function signHs256Jwt(payload: Record<string, unknown>, secret: string): string {
  const encode = (obj: Record<string, unknown>) =>
    Buffer.from(JSON.stringify(obj)).toString('base64url');
  const header = encode({ alg: 'HS256', typ: 'JWT' });
  const body = encode(payload);
  const sig = crypto.createHmac('sha256', secret).update(`${header}.${body}`).digest('base64url');
  return `${header}.${body}.${sig}`;
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
