import { useEffect, useRef, useState } from 'react';
import { RefreshCw, Server, Terminal } from 'lucide-react';
import type { DocumentMode, OnlyOfficeBuilderCommand } from '../core/types';

interface OnlyOfficeFrameProps {
  mode: DocumentMode;
  docId: string;
  title: string;
  builderQueue: OnlyOfficeBuilderCommand[];
  onSwitchToCanvas: () => void;
}

interface OnlyOfficeConfigResponse {
  available: boolean;
  serverUrl?: string;
  config?: Record<string, unknown>;
  reason: string;
}

declare global {
  interface Window {
    DocsAPI?: {
      DocEditor: new (id: string, config: Record<string, unknown>) => { destroyEditor?: () => void };
    };
  }
}

export function OnlyOfficeFrame({
  mode,
  docId,
  title,
  builderQueue,
  onSwitchToCanvas,
}: OnlyOfficeFrameProps) {
  const [serverUrlInput, setServerUrlInput] = useState('');
  const [status, setStatus] = useState<OnlyOfficeConfigResponse | null>(null);
  const [checking, setChecking] = useState(true);
  const editorContainerId = 'onlyoffice-editor-mount';
  const editorInstanceRef = useRef<{ destroyEditor?: () => void } | null>(null);

  const checkServer = async (overrideUrl?: string) => {
    setChecking(true);
    try {
      const qs = new URLSearchParams({
        mode,
        docId,
        title,
      });
      if (overrideUrl?.trim()) {
        qs.set('serverUrl', overrideUrl.trim());
      }
      const res = await fetch(`/api/onlyoffice/config?${qs.toString()}`);
      const data = (await res.json()) as OnlyOfficeConfigResponse;
      setStatus(data);

      if (data.available && data.serverUrl && data.config) {
        await mountDocsApi(data.serverUrl, data.config);
      }
    } catch (err) {
      setStatus({
        available: false,
        reason: err instanceof Error ? err.message : 'Unable to reach ONLYOFFICE config endpoint.',
      });
    } finally {
      setChecking(false);
    }
  };

  const mountDocsApi = async (serverUrl: string, config: Record<string, unknown>) => {
    if (!window.DocsAPI) {
      await new Promise<void>((resolve, reject) => {
        const script = document.createElement('script');
        script.src = `${serverUrl}/web-apps/apps/api/documents/api.js`;
        script.async = true;
        script.onload = () => resolve();
        script.onerror = () => reject(new Error('Failed to load ONLYOFFICE DocsAPI script.'));
        document.head.appendChild(script);
      });
    }
    if (editorInstanceRef.current?.destroyEditor) {
      editorInstanceRef.current.destroyEditor();
    }
    if (window.DocsAPI) {
      editorInstanceRef.current = new window.DocsAPI.DocEditor(editorContainerId, {
        ...config,
        width: '100%',
        height: '100%',
      });
    }
  };

  useEffect(() => {
    void checkServer();
    return () => {
      if (editorInstanceRef.current?.destroyEditor) {
        editorInstanceRef.current.destroyEditor();
      }
    };
  }, [mode]);

  return (
    <div className="flex h-full flex-col bg-slate-50 dark:bg-slate-900">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-white px-4 py-2.5 text-xs dark:border-slate-800 dark:bg-slate-950">
        <div className="flex items-center gap-2 text-slate-600 dark:text-slate-300">
          <Server className="h-4 w-4 text-blue-600 dark:text-blue-400" aria-hidden="true" />
          <span className="font-semibold">ONLYOFFICE Document Server Bridge</span>
          <span aria-hidden="true">·</span>
          <span>{checking ? 'Probing healthcheck...' : status?.available ? 'Connected' : 'Offline Fallback Active'}</span>
        </div>

        <div className="flex items-center gap-2">
          <input
            type="url"
            aria-label="ONLYOFFICE Document Server URL"
            value={serverUrlInput}
            onChange={(e) => setServerUrlInput(e.target.value)}
            placeholder="http://localhost:8080"
            className="h-8 w-48 rounded-md border border-slate-200 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
          />
          <button
            type="button"
            onClick={() => checkServer(serverUrlInput)}
            className="inline-flex h-8 items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
          >
            <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Connect</span>
          </button>
        </div>
      </div>

      {status?.available ? (
        <div id={editorContainerId} className="flex-1 w-full" />
      ) : (
        <div className="flex flex-1 flex-col items-center justify-center overflow-y-auto p-6">
          <div className="w-full max-w-2xl rounded-xl border border-slate-200 bg-white p-6 shadow-xs dark:border-slate-800 dark:bg-slate-950">
            <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              ONLYOFFICE Document Server Not Running
            </h3>
            <p className="mt-1.5 text-sm leading-relaxed text-slate-600 dark:text-slate-400">
              {status?.reason ||
                'Connect a self-hosted ONLYOFFICE Document Server to edit directly inside the native ONLYOFFICE frame.'}
            </p>

            <div className="mt-4 rounded-lg border border-slate-200 bg-slate-950 p-3.5 font-mono text-xs text-slate-200">
              <div className="mb-1.5 flex items-center gap-1.5 text-slate-400">
                <Terminal className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Start ONLYOFFICE locally with Docker Compose</span>
              </div>
              <pre className="overflow-x-auto leading-relaxed">
                docker compose up -d onlyoffice-document-server{'\n'}
                # Then set ONLYOFFICE_SERVER_URL=http://localhost:8080
              </pre>
            </div>

            <div className="mt-4 flex flex-wrap items-center justify-between gap-3">
              <span className="text-xs text-slate-500 dark:text-slate-400 tabular-nums">
                {builderQueue.length} Document Builder commands queued & synced with Live Canvas
              </span>
              <button
                type="button"
                onClick={onSwitchToCanvas}
                className="inline-flex h-9 items-center rounded-lg bg-blue-700 px-4 text-xs font-medium text-white hover:bg-blue-800 transition-colors dark:bg-blue-600 dark:hover:bg-blue-500"
              >
                Use Built-in Interactive Canvas
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
