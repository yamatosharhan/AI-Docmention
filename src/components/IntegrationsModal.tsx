import { useState } from 'react';
import {
  ArrowDown,
  ArrowUp,
  CheckCircle2,
  KeyRound,
  Plug,
  X,
  XCircle,
} from 'lucide-react';
import { getKeychainAdapter } from '../core/storageAdapter';
import type { ProviderConfig, ProviderId, ProviderTier } from '../core/types';

interface IntegrationsModalProps {
  isOpen: boolean;
  onClose: () => void;
  providers: ProviderConfig[];
  onUpdateProviders: (next: ProviderConfig[]) => void;
  geminiServerActive: boolean;
}

const TIER_SECTIONS: Array<{ tier: ProviderTier; title: string; subtitle: string }> = [
  {
    tier: 'connected',
    title: 'Connected',
    subtitle: 'Pre-structured primary and immediate failover providers in your routing chain',
  },
  {
    tier: 'popular',
    title: 'Popular',
    subtitle: 'Quick-connect commercial endpoints for specialized reasoning and editorial tasks',
  },
  {
    tier: 'local_custom',
    title: 'Local & Custom',
    subtitle: 'On-device runtimes (Ollama, LM Studio) and custom OpenAI-compatible gateways',
  },
];

export function IntegrationsModal({
  isOpen,
  onClose,
  providers,
  onUpdateProviders,
  geminiServerActive,
}: IntegrationsModalProps) {
  const keychain = getKeychainAdapter();
  const [keyDrafts, setKeyDrafts] = useState<Record<string, string>>({});
  const [testResults, setTestResults] = useState<
    Record<string, { ok: boolean; message: string } | undefined>
  >({});
  const [testingId, setTestingId] = useState<string | null>(null);

  if (!isOpen) return null;

  const sorted = [...providers].sort((a, b) => a.priority - b.priority);

  const toggleEnabled = (id: ProviderId) => {
    onUpdateProviders(
      providers.map((p) => (p.id === id ? { ...p, enabled: !p.enabled } : p))
    );
  };

  const updateProviderField = (id: ProviderId, patch: Partial<ProviderConfig>) => {
    onUpdateProviders(providers.map((p) => (p.id === id ? { ...p, ...patch } : p)));
  };

  const movePriority = (id: ProviderId, direction: 'up' | 'down') => {
    const idx = sorted.findIndex((p) => p.id === id);
    if (idx === -1) return;
    const swapIdx = direction === 'up' ? idx - 1 : idx + 1;
    if (swapIdx < 0 || swapIdx >= sorted.length) return;

    const reordered = [...sorted];
    const [item] = reordered.splice(idx, 1);
    reordered.splice(swapIdx, 0, item);

    onUpdateProviders(
      reordered.map((p, index) => ({
        ...p,
        priority: index + 1,
      }))
    );
  };

  const handleSaveKey = (id: ProviderId) => {
    const val = keyDrafts[id] ?? '';
    keychain.setSecret(id, val);
    setKeyDrafts((prev) => ({ ...prev, [id]: '' }));
    if (val.trim()) {
      updateProviderField(id, { enabled: true });
    }
  };

  const handleClearKey = (id: ProviderId) => {
    keychain.deleteSecret(id);
    setKeyDrafts((prev) => ({ ...prev, [id]: '' }));
  };

  const handleTest = async (provider: ProviderConfig) => {
    setTestingId(provider.id);
    try {
      const storedKey = provider.serverManagedKey ? undefined : keychain.getSecret(provider.id);
      const res = await fetch('/api/providers/test', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          providerId: provider.id,
          baseUrl: provider.baseUrl,
          apiKey: storedKey,
          protocol: provider.protocol,
        }),
      });
      const data = (await res.json()) as { ok: boolean; message: string };
      setTestResults((prev) => ({ ...prev, [provider.id]: data }));
    } catch (err) {
      setTestResults((prev) => ({
        ...prev,
        [provider.id]: {
          ok: false,
          message: err instanceof Error ? err.message : 'Test request failed.',
        },
      }));
    } finally {
      setTestingId(null);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="integrations-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4 backdrop-blur-xs"
    >
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-xl dark:border-slate-800 dark:bg-slate-950">
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-4 dark:border-slate-800">
          <div>
            <h2
              id="integrations-modal-title"
              className="font-display text-lg font-bold text-slate-900 dark:text-slate-100"
            >
              Integrations & Failover Routing Chain
            </h2>
            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
              Vault adapter: <span className="font-mono">{keychain.vaultType}</span> · Priority order
              governs mid-stream HTTP 429 automatic failover
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close Integrations dialog"
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        {/* Scrollable 3-Tier Content */}
        <div className="flex-1 overflow-y-auto px-6 py-5 space-y-8">
          {TIER_SECTIONS.map((section) => {
            const tierProviders = sorted.filter((p) => p.tier === section.tier);
            return (
              <section key={section.tier} aria-label={section.title}>
                <div className="mb-3 border-b border-slate-100 pb-2 dark:border-slate-800">
                  <h3 className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                    {section.title}
                  </h3>
                  <p className="text-xs text-slate-500 dark:text-slate-400">{section.subtitle}</p>
                </div>

                <div className="divide-y divide-slate-200 rounded-lg border border-slate-200 dark:divide-slate-800 dark:border-slate-800">
                  {tierProviders.map((prov) => {
                    const hasStoredKey = prov.serverManagedKey
                      ? geminiServerActive
                      : keychain.hasSecret(prov.id);
                    const statusLabel = prov.serverManagedKey
                      ? geminiServerActive
                        ? 'Server Active'
                        : 'Server Secret Unset'
                      : !prov.requiresKey
                        ? prov.enabled
                          ? 'Ready'
                          : 'Standby'
                        : hasStoredKey
                          ? 'Key Stored'
                          : 'Needs Key';

                    const testRes = testResults[prov.id];

                    return (
                      <div key={prov.id} className="p-4 space-y-3">
                        <div className="flex flex-wrap items-center justify-between gap-3">
                          <div className="min-w-0 flex-1">
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="font-mono text-xs font-semibold text-slate-400 tabular-nums">
                                #{prov.priority}
                              </span>
                              <span className="font-display text-sm font-semibold text-slate-900 dark:text-slate-100">
                                {prov.name}
                              </span>
                              <span aria-hidden="true" className="text-slate-300 dark:text-slate-700">
                                ·
                              </span>
                              <span
                                className={`text-xs font-medium ${
                                  statusLabel === 'Server Active' ||
                                  statusLabel === 'Key Stored' ||
                                  statusLabel === 'Ready'
                                    ? 'text-emerald-700 dark:text-emerald-400'
                                    : 'text-slate-500 dark:text-slate-400'
                                }`}
                              >
                                {statusLabel}
                              </span>
                            </div>
                            <p className="mt-0.5 text-xs text-slate-500 dark:text-slate-400">
                              {prov.description}
                            </p>
                          </div>

                          <div className="flex items-center gap-1.5 shrink-0">
                            <button
                              type="button"
                              onClick={() => movePriority(prov.id, 'up')}
                              aria-label={`Move ${prov.name} up in priority`}
                              className="inline-flex h-8 w-8 items-center justify-center rounded border border-slate-200 text-slate-500 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-400 dark:hover:bg-slate-800"
                            >
                              <ArrowUp className="h-3.5 w-3.5" aria-hidden="true" />
                            </button>
                            <button
                              type="button"
                              onClick={() => movePriority(prov.id, 'down')}
                              aria-label={`Move ${prov.name} down in priority`}
                              className="inline-flex h-8 w-8 items-center justify-center rounded border border-slate-200 text-slate-500 hover:bg-slate-50 dark:border-slate-700 dark:text-slate-400 dark:hover:bg-slate-800"
                            >
                              <ArrowDown className="h-3.5 w-3.5" aria-hidden="true" />
                            </button>
                            <button
                              type="button"
                              onClick={() => handleTest(prov)}
                              disabled={testingId === prov.id}
                              className="inline-flex h-8 items-center gap-1 rounded border border-slate-200 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200 dark:hover:bg-slate-800"
                            >
                              <Plug className="h-3.5 w-3.5" aria-hidden="true" />
                              <span>{testingId === prov.id ? 'Testing...' : 'Test'}</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => toggleEnabled(prov.id)}
                              aria-pressed={prov.enabled}
                              className={`inline-flex h-8 items-center rounded px-3 text-xs font-medium transition-colors ${
                                prov.enabled
                                  ? 'bg-blue-700 text-white hover:bg-blue-800 dark:bg-blue-600'
                                  : 'border border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300'
                              }`}
                            >
                              {prov.enabled ? 'Enabled' : 'Disabled'}
                            </button>
                          </div>
                        </div>

                        {/* Configuration Controls */}
                        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
                          <div>
                            <label
                              htmlFor={`model-${prov.id}`}
                              className="block text-[11px] font-medium text-slate-500 dark:text-slate-400"
                            >
                              Default Model
                            </label>
                            <input
                              id={`model-${prov.id}`}
                              type="text"
                              value={prov.defaultModel}
                              onChange={(e) => {
                                const val = e.target.value;
                                const nextModels = prov.models.includes(val)
                                  ? prov.models
                                  : [val, ...prov.models];
                                updateProviderField(prov.id, {
                                  defaultModel: val,
                                  models: nextModels,
                                });
                              }}
                              className="mt-1 h-8 w-full rounded-md border border-slate-200 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                            />
                          </div>

                          {prov.serverManagedKey ? (
                            <div className="flex flex-col justify-end">
                              <div className="flex h-8 items-center gap-2 rounded-md border border-slate-200 bg-slate-50 px-2.5 text-xs text-slate-600 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300">
                                <KeyRound className="h-3.5 w-3.5 shrink-0 text-blue-600 dark:text-blue-400" />
                                <span className="truncate">
                                  Managed automatically via server environment
                                </span>
                              </div>
                            </div>
                          ) : (
                            <div>
                              <label
                                htmlFor={`endpoint-${prov.id}`}
                                className="block text-[11px] font-medium text-slate-500 dark:text-slate-400"
                              >
                                API Base URL
                              </label>
                              <input
                                id={`endpoint-${prov.id}`}
                                type="url"
                                value={prov.baseUrl}
                                onChange={(e) =>
                                  updateProviderField(prov.id, { baseUrl: e.target.value })
                                }
                                className="mt-1 h-8 w-full rounded-md border border-slate-200 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                              />
                            </div>
                          )}
                        </div>

                        {/* External BYOK Vault Input (Never shown for server-managed Gemini) */}
                        {!prov.serverManagedKey && (
                          <div className="flex flex-wrap items-center gap-2">
                            <label htmlFor={`secret-${prov.id}`} className="sr-only">
                              {prov.name} access token
                            </label>
                            <input
                              id={`secret-${prov.id}`}
                              type="password"
                              value={keyDrafts[prov.id] ?? ''}
                              onChange={(e) =>
                                setKeyDrafts((prev) => ({ ...prev, [prov.id]: e.target.value }))
                              }
                              placeholder={
                                hasStoredKey
                                  ? 'Token stored in vault (enter new token to replace)'
                                  : `Optional ${prov.name} token for direct routing`
                              }
                              className="h-8 min-w-[220px] flex-1 rounded-md border border-slate-200 bg-white px-2.5 font-mono text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
                            />
                            <button
                              type="button"
                              onClick={() => handleSaveKey(prov.id)}
                              disabled={!(keyDrafts[prov.id] ?? '').trim()}
                              className="inline-flex h-8 items-center rounded-md border border-slate-200 bg-slate-50 px-3 text-xs font-medium text-slate-700 hover:bg-slate-100 disabled:opacity-40 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                            >
                              Save to Vault
                            </button>
                            {hasStoredKey && (
                              <button
                                type="button"
                                onClick={() => handleClearKey(prov.id)}
                                className="inline-flex h-8 items-center rounded-md px-2.5 text-xs font-medium text-red-600 hover:bg-red-50 dark:text-red-400 dark:hover:bg-red-950/40"
                              >
                                Clear
                              </button>
                            )}
                          </div>
                        )}

                        {testRes && (
                          <div
                            className={`flex items-center gap-1.5 text-xs ${
                              testRes.ok
                                ? 'text-emerald-700 dark:text-emerald-400'
                                : 'text-amber-700 dark:text-amber-400'
                            }`}
                          >
                            {testRes.ok ? (
                              <CheckCircle2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                            ) : (
                              <XCircle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                            )}
                            <span>{testRes.message}</span>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
              </section>
            );
          })}
        </div>

        {/* Footer */}
        <div className="flex items-center justify-end border-t border-slate-200 px-6 py-3 dark:border-slate-800">
          <button
            type="button"
            onClick={onClose}
            className="inline-flex h-9 items-center rounded-lg bg-slate-900 px-4 text-xs font-medium text-white hover:bg-slate-800 dark:bg-blue-600 dark:hover:bg-blue-500"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
}
