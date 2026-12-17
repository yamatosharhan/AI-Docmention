import { X } from 'lucide-react';

interface ArchitectureModalProps {
  isOpen: boolean;
  onClose: () => void;
}

export function ArchitectureModal({ isOpen, onClose }: ArchitectureModalProps) {
  if (!isOpen) return null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="arch-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4 backdrop-blur-xs"
    >
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl dark:border-slate-800 dark:bg-slate-950">
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div>
            <h2
              id="arch-modal-title"
              className="font-display text-lg font-bold text-slate-900 dark:text-slate-100"
            >
              System Architecture & Cross-Platform Blueprint
            </h2>
            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
              Web SPA + Express SSE Router · Tauri / Electron Desktop · Capacitor Android
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Architecture blueprint"
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-5 space-y-6 text-sm text-slate-700 dark:text-slate-300">
          <section>
            <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              01. Cross-Platform Core Isolation
            </h3>
            <p className="mt-1.5 leading-relaxed">
              All domain models, incremental stream parsers, OOXML binary engines, and storage
              abstractions live inside <code className="font-mono text-xs">src/core/</code> with
              zero browser-specific coupling. Packaging for Desktop or Android requires only
              registering a native adapter via{' '}
              <code className="font-mono text-xs">registerKeychainAdapter()</code> and{' '}
              <code className="font-mono text-xs">registerStorageAdapter()</code>.
            </p>
            <div className="mt-3 overflow-x-auto rounded-lg border border-slate-200 dark:border-slate-800">
              <table className="w-full border-collapse text-left text-xs tabular-nums">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 dark:border-slate-800 dark:bg-slate-900">
                    <th className="px-3 py-2 font-semibold">Target</th>
                    <th className="px-3 py-2 font-semibold">Shell Runtime</th>
                    <th className="px-3 py-2 font-semibold">Credential Vault</th>
                    <th className="px-3 py-2 font-semibold">Office Engine</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-200 dark:divide-slate-800">
                  <tr>
                    <td className="px-3 py-2 font-medium">Web (Today)</td>
                    <td className="px-3 py-2">React 19 + Vite + Express</td>
                    <td className="px-3 py-2">Server Secrets + Session Vault</td>
                    <td className="px-3 py-2">ONLYOFFICE Server / Live Canvas</td>
                  </tr>
                  <tr>
                    <td className="px-3 py-2 font-medium">Desktop</td>
                    <td className="px-3 py-2">Tauri 2 or Electron</td>
                    <td className="px-3 py-2">OS Keychain / safeStorage</td>
                    <td className="px-3 py-2">Local Docker ONLYOFFICE / Canvas</td>
                  </tr>
                  <tr>
                    <td className="px-3 py-2 font-medium">Android</td>
                    <td className="px-3 py-2">Capacitor 6 WebView</td>
                    <td className="px-3 py-2">Android Keystore Plugin</td>
                    <td className="px-3 py-2">Touch Responsive Live Canvas</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </section>

          <section>
            <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              02. Stateful Auto Router & Mid-Stream Failover Flow
            </h3>
            <ol className="mt-2 list-decimal space-y-1.5 pl-5 leading-relaxed">
              <li>
                Prompt + conversation history + live <code className="font-mono text-xs">.docx/.pptx</code>{' '}
                structural snapshot + focused selection context are dispatched to{' '}
                <code className="font-mono text-xs">POST /api/ai/stream</code>.
              </li>
              <li>
                <code className="font-mono text-xs">executeStatefulAutoRouter()</code> streams
                tokens while buffering <code className="font-mono text-xs">accumulatedContent</code>.
              </li>
              <li>
                If HTTP 429, quota exhaustion, or a socket drop hits mid-stream, the SSE stream
                stays open, a <code className="font-mono text-xs">failover</code> event notifies the
                UI, and the next healthy provider receives the already-generated directives as
                continuation context.
              </li>
              <li>
                <code className="font-mono text-xs">IncrementalOfficeStreamParser</code> extracts{' '}
                <code className="font-mono text-xs">&lt;&lt;&lt;OP ...&gt;&gt;&gt;</code> directives
                on the fly and emits both live React canvas patches and ONLYOFFICE Document Builder
                JS scripts.
              </li>
            </ol>
          </section>

          <section>
            <h3 className="font-display text-base font-semibold text-slate-900 dark:text-slate-100">
              03. Self-Hosted ONLYOFFICE Docker Quickstart
            </h3>
            <pre className="mt-2 overflow-x-auto rounded-lg bg-slate-950 p-3.5 font-mono text-xs leading-relaxed text-slate-200">
              {`docker compose up -d onlyoffice-document-server\n# Verify health: curl http://localhost:8080/healthcheck`}
            </pre>
          </section>
        </div>

        <div className="flex items-center justify-end border-t border-slate-200 px-6 py-3 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-9 items-center rounded-lg bg-slate-900 px-4 text-xs font-medium text-white hover:bg-slate-800 dark:bg-blue-600 dark:hover:bg-blue-500"
          >
            Close
          </button>
        </div>
      </div>
    </div>
  );
}
