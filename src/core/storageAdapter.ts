/**
 * Cross-Platform Storage & Keychain Abstraction Layer
 *
 * Web: Uses localStorage + in-memory session cache (never stores server-managed keys).
 * Desktop (Tauri / Electron): Swap in Tauri Stronghold / Electron safeStorage adapter via `registerStorageAdapter`.
 * Mobile (Capacitor Android): Swap in `@capacitor/preferences` + Android Keystore plugin.
 */

export interface StorageAdapter {
  readonly platform: 'web' | 'tauri' | 'electron' | 'capacitor';
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

export interface KeychainAdapter {
  readonly vaultType: 'web-session' | 'tauri-stronghold' | 'electron-safestorage' | 'android-keystore';
  getSecret(providerId: string): string;
  setSecret(providerId: string, secret: string): void;
  deleteSecret(providerId: string): void;
  hasSecret(providerId: string): boolean;
}

const memoryFallback = new Map<string, string>();

class WebStorageAdapter implements StorageAdapter {
  readonly platform = 'web' as const;

  getItem(key: string): string | null {
    try {
      if (typeof window !== 'undefined' && window.localStorage) {
        return window.localStorage.getItem(key);
      }
    } catch {
      // Fallback to in-memory store in restricted contexts
    }
    return memoryFallback.get(key) ?? null;
  }

  setItem(key: string, value: string): void {
    try {
      if (typeof window !== 'undefined' && window.localStorage) {
        window.localStorage.setItem(key, value);
        return;
      }
    } catch {
      // Ignore quota/privacy errors
    }
    memoryFallback.set(key, value);
  }

  removeItem(key: string): void {
    try {
      if (typeof window !== 'undefined' && window.localStorage) {
        window.localStorage.removeItem(key);
      }
    } catch {
      // Ignore
    }
    memoryFallback.delete(key);
  }
}

class WebVaultKeychainAdapter implements KeychainAdapter {
  readonly vaultType = 'web-session' as const;
  private readonly prefix = 'aidoc_keyvault_v1:';
  private readonly cache = new Map<string, string>();

  getSecret(providerId: string): string {
    const inMem = this.cache.get(providerId);
    if (inMem !== undefined) return inMem;
    try {
      if (typeof window !== 'undefined' && window.sessionStorage) {
        const encoded = window.sessionStorage.getItem(this.prefix + providerId);
        if (encoded) {
          const decoded = decodeURIComponent(atob(encoded));
          this.cache.set(providerId, decoded);
          return decoded;
        }
      }
    } catch {
      // Ignore storage access restrictions
    }
    return '';
  }

  setSecret(providerId: string, secret: string): void {
    const trimmed = secret.trim();
    if (!trimmed) {
      this.deleteSecret(providerId);
      return;
    }
    this.cache.set(providerId, trimmed);
    try {
      if (typeof window !== 'undefined' && window.sessionStorage) {
        window.sessionStorage.setItem(
          this.prefix + providerId,
          btoa(encodeURIComponent(trimmed))
        );
      }
    } catch {
      // Ignore
    }
  }

  deleteSecret(providerId: string): void {
    this.cache.delete(providerId);
    try {
      if (typeof window !== 'undefined' && window.sessionStorage) {
        window.sessionStorage.removeItem(this.prefix + providerId);
      }
    } catch {
      // Ignore
    }
  }

  hasSecret(providerId: string): boolean {
    return this.getSecret(providerId).length > 0;
  }
}

let activeStorageAdapter: StorageAdapter = new WebStorageAdapter();
let activeKeychainAdapter: KeychainAdapter = new WebVaultKeychainAdapter();

export function registerStorageAdapter(adapter: StorageAdapter): void {
  activeStorageAdapter = adapter;
}

export function registerKeychainAdapter(adapter: KeychainAdapter): void {
  activeKeychainAdapter = adapter;
}

export function getStorageAdapter(): StorageAdapter {
  return activeStorageAdapter;
}

export function getKeychainAdapter(): KeychainAdapter {
  return activeKeychainAdapter;
}

export function detectRuntimeTarget(): 'web' | 'tauri' | 'electron' | 'capacitor' {
  if (typeof window === 'undefined') return 'web';
  const win = window as unknown as Record<string, unknown>;
  if (win.__TAURI__ || win.__TAURI_INTERNALS__) return 'tauri';
  if (win.Capacitor) return 'capacitor';
  if (typeof navigator !== 'undefined' && navigator.userAgent.toLowerCase().includes('electron')) {
    return 'electron';
  }
  return 'web';
}
