/**
 * @agentbuff/tokens — Cross-Product Theme Runtime
 *
 * Synchronizes theme mode (`light` | `dark` | `soft`) across all 6 AgentBuff
 * products in real time via:
 *   1. Same-origin Cookie (`ab_theme=...; path=/; SameSite=Lax`)
 *   2. localStorage (`agentbuff.theme`) + storage events across tabs
 *   3. BroadcastChannel (`agentbuff-theme`) for instant same-origin tab sync
 *   4. Optional URL query handoff (`?theme=dark`) for cross-port dev switches
 *   5. Optional Core preferences persistence hook (`syncToCore`)
 */

export type ThemeMode = 'light' | 'dark' | 'soft';

export interface ThemeMeta {
  id: ThemeMode;
  label: string;
  labelEn: string;
  description: string;
  colorScheme: 'light' | 'dark';
  swatchBg: string;
  swatchStage: string;
  swatchInk: string;
}

export const THEME_OPTIONS: readonly ThemeMeta[] = [
  {
    id: 'light',
    label: '纯净白',
    labelEn: 'Light',
    description: '中性极简白，清澈通透',
    colorScheme: 'light',
    swatchBg: '#f6f6f7',
    swatchStage: '#ffffff',
    swatchInk: '#171717',
  },
  {
    id: 'dark',
    label: '深邃黑',
    labelEn: 'Dark',
    description: '中性哑光黑，零蓝灰偏色',
    colorScheme: 'dark',
    swatchBg: '#121214',
    swatchStage: '#17171a',
    swatchInk: '#f4f4f5',
  },
  {
    id: 'soft',
    label: '柔光暖',
    labelEn: 'Soft',
    description: '低眩光宣纸暖调，久看舒适',
    colorScheme: 'light',
    swatchBg: '#f1ede4',
    swatchStage: '#faf7f1',
    swatchInk: '#38322b',
  },
] as const;

export const THEME_COOKIE_NAME = 'ab_theme';
export const THEME_STORAGE_KEY = 'agentbuff.theme';
export const THEME_CHANNEL_NAME = 'agentbuff-theme';

const LEGACY_STORAGE_KEYS = [
  'studio_theme',
  'kiln_theme',
  'rivetTheme',
  'frame_theme',
  'oo-theme',
  'agentbuff_theme',
] as const;

export interface ThemeSyncOptions {
  /** Fallback theme when nothing is persisted yet. Defaults to `'light'`. */
  defaultTheme?: ThemeMode;
  /** Whether to honor `?theme=` URL query parameter on init. Defaults to `true`. */
  readQueryParam?: boolean;
  /** Optional Core preferences sync callback invoked on user theme changes. */
  syncToCore?: (theme: ThemeMode) => void | Promise<void>;
  /** Also maintain legacy `.oo-theme--*` classes on documentElement. Defaults to `true`. */
  syncLegacyClasses?: boolean;
}

export interface SetThemeOptions {
  /** Skip broadcasting to other tabs (used internally when applying incoming sync). */
  silentBroadcast?: boolean;
  /** Skip invoking Core preferences sync hook. */
  skipCoreSync?: boolean;
  /** Also update legacy `.oo-theme--*` classes. Defaults to `true`. */
  syncLegacyClasses?: boolean;
}

export type ThemeChangeListener = (theme: ThemeMode) => void;

const listeners = new Set<ThemeChangeListener>();
let currentTheme: ThemeMode = 'light';
let coreSyncHook: ((theme: ThemeMode) => void | Promise<void>) | null = null;
let channel: BroadcastChannel | null = null;
let initialized = false;
let cleanupFns: Array<() => void> = [];

/**
 * Normalize legacy or canonical theme strings into `ThemeMode`.
 */
export function normalizeTheme(raw: string | null | undefined): ThemeMode | null {
  if (!raw) return null;
  const cleaned = raw.trim().toLowerCase();
  if (cleaned === 'light' || cleaned === 'office-light') return 'light';
  if (cleaned === 'dark' || cleaned === 'office-dark') return 'dark';
  if (cleaned === 'soft' || cleaned === 'office-soft' || cleaned === 'warm') return 'soft';
  return null;
}

function readCookie(name: string): string | null {
  if (typeof document === 'undefined' || !document.cookie) return null;
  const parts = document.cookie.split(';');
  const prefix = `${name}=`;
  for (const part of parts) {
    const trimmed = part.trim();
    if (trimmed.startsWith(prefix)) {
      return decodeURIComponent(trimmed.slice(prefix.length));
    }
  }
  return null;
}

function writeCookie(name: string, value: string): void {
  if (typeof document === 'undefined') return;
  try {
    document.cookie = `${name}=${encodeURIComponent(value)}; path=/; max-age=31536000; SameSite=Lax`;
  } catch {
    // Ignore cookie errors in restricted contexts (e.g., opaque origin)
  }
}

function readStorage(key: string): string | null {
  if (typeof window === 'undefined') return null;
  try {
    return window.localStorage.getItem(key);
  } catch {
    return null;
  }
}

function writeStorage(key: string, value: string): void {
  if (typeof window === 'undefined') return;
  try {
    window.localStorage.setItem(key, value);
  } catch {
    // Ignore storage quota or sandbox errors
  }
}

function readQueryTheme(): ThemeMode | null {
  if (typeof window === 'undefined') return null;
  try {
    const params = new URLSearchParams(window.location.search);
    return normalizeTheme(params.get('theme'));
  } catch {
    return null;
  }
}

/**
 * Apply theme attributes and optional legacy `.oo-theme--*` classes to the DOM.
 */
export function applyThemeToDom(theme: ThemeMode, syncLegacyClasses = true): void {
  if (typeof document === 'undefined') return;
  const root = document.documentElement;
  root.setAttribute('data-theme', theme);
  root.style.colorScheme = theme === 'dark' ? 'dark' : 'light';

  if (syncLegacyClasses) {
    root.classList.remove(
      'oo-theme--light',
      'oo-theme--dark',
      'oo-theme--soft',
      'oo-theme--office-light',
      'oo-theme--office-dark',
      'oo-theme--office-soft',
    );
    root.classList.add(`oo-theme--${theme}`, `oo-theme--office-${theme}`);
  }
}

/**
 * Read the active theme across cookie -> localStorage -> legacy keys -> DOM -> fallback.
 */
export function getTheme(fallback: ThemeMode = 'light'): ThemeMode {
  if (typeof document !== 'undefined') {
    const fromCookie = normalizeTheme(readCookie(THEME_COOKIE_NAME));
    if (fromCookie) return fromCookie;

    const fromStorage = normalizeTheme(readStorage(THEME_STORAGE_KEY));
    if (fromStorage) return fromStorage;

    for (const legacyKey of LEGACY_STORAGE_KEYS) {
      const legacyVal = normalizeTheme(readStorage(legacyKey));
      if (legacyVal) return legacyVal;
    }

    const fromDom = normalizeTheme(document.documentElement.getAttribute('data-theme'));
    if (fromDom) return fromDom;
  }
  return initialized ? currentTheme : fallback;
}

function notifyListeners(theme: ThemeMode): void {
  for (const listener of listeners) {
    try {
      listener(theme);
    } catch {
      // Isolate listener errors so other subscribers still update
    }
  }
}

/**
 * Register or replace the optional Core user preferences sync hook.
 */
export function registerCoreThemeSync(
  syncFn: ((theme: ThemeMode) => void | Promise<void>) | null,
): void {
  coreSyncHook = syncFn;
}

/**
 * Update the active theme and sync across cookie, localStorage, BroadcastChannel,
 * DOM attributes, and optional Core preferences hook.
 */
export function setTheme(theme: ThemeMode, options: SetThemeOptions = {}): ThemeMode {
  const normalized = normalizeTheme(theme) ?? 'light';
  const changed = currentTheme !== normalized;
  currentTheme = normalized;

  applyThemeToDom(normalized, options.syncLegacyClasses ?? true);
  writeCookie(THEME_COOKIE_NAME, normalized);
  writeStorage(THEME_STORAGE_KEY, normalized);

  if (!options.silentBroadcast && channel) {
    try {
      channel.postMessage({ type: 'agentbuff:theme', theme: normalized });
    } catch {
      // Ignore closed channel errors
    }
  }

  if (!options.skipCoreSync && coreSyncHook) {
    try {
      void coreSyncHook(normalized);
    } catch {
      // Never block UI theme switching on remote sync failure
    }
  }

  if (changed || !initialized) {
    notifyListeners(normalized);
  }
  return normalized;
}

/**
 * Cycle through light -> dark -> soft -> light.
 */
export function cycleTheme(): ThemeMode {
  const current = getTheme(currentTheme);
  const next: ThemeMode = current === 'light' ? 'dark' : current === 'dark' ? 'soft' : 'light';
  return setTheme(next);
}

/**
 * Subscribe to theme changes. Returns an unsubscribe function.
 */
export function subscribeTheme(callback: ThemeChangeListener): () => void {
  listeners.add(callback);
  return () => {
    listeners.delete(callback);
  };
}

/**
 * Initialize AgentBuff theme runtime on app boot.
 * Idempotent — calling again updates hooks/options cleanly without duplicating listeners.
 */
export function initTheme(options: ThemeSyncOptions = {}): ThemeMode {
  const {
    defaultTheme = 'light',
    readQueryParam = true,
    syncToCore,
    syncLegacyClasses = true,
  } = options;

  if (syncToCore !== undefined) {
    coreSyncHook = syncToCore;
  }

  const fromQuery = readQueryParam ? readQueryTheme() : null;
  const resolved = fromQuery ?? getTheme(defaultTheme);
  currentTheme = resolved;

  applyThemeToDom(resolved, syncLegacyClasses);
  writeCookie(THEME_COOKIE_NAME, resolved);
  writeStorage(THEME_STORAGE_KEY, resolved);

  if (!initialized && typeof window !== 'undefined') {
    if (typeof BroadcastChannel !== 'undefined') {
      try {
        channel = new BroadcastChannel(THEME_CHANNEL_NAME);
        const onMessage = (event: MessageEvent) => {
          const incoming = normalizeTheme(
            typeof event.data === 'string' ? event.data : event.data?.theme,
          );
          if (incoming && incoming !== currentTheme) {
            setTheme(incoming, {
              silentBroadcast: true,
              skipCoreSync: true,
              syncLegacyClasses,
            });
          }
        };
        channel.addEventListener('message', onMessage);
        cleanupFns.push(() => {
          channel?.removeEventListener('message', onMessage);
          channel?.close();
          channel = null;
        });
      } catch {
        channel = null;
      }
    }

    const onStorage = (event: StorageEvent) => {
      if (event.key !== THEME_STORAGE_KEY) return;
      const incoming = normalizeTheme(event.newValue);
      if (incoming && incoming !== currentTheme) {
        setTheme(incoming, {
          silentBroadcast: true,
          skipCoreSync: true,
          syncLegacyClasses,
        });
      }
    };
    window.addEventListener('storage', onStorage);
    cleanupFns.push(() => window.removeEventListener('storage', onStorage));

    const onVisibility = () => {
      if (document.visibilityState !== 'visible') return;
      const fromCookie = normalizeTheme(readCookie(THEME_COOKIE_NAME));
      if (fromCookie && fromCookie !== currentTheme) {
        setTheme(fromCookie, {
          silentBroadcast: true,
          skipCoreSync: true,
          syncLegacyClasses,
        });
      }
    };
    document.addEventListener('visibilitychange', onVisibility);
    cleanupFns.push(() => document.removeEventListener('visibilitychange', onVisibility));

    initialized = true;
  }

  return resolved;
}

/**
 * Tear down global listeners (primarily for unit tests).
 */
export function _resetThemeRuntimeForTests(): void {
  for (const fn of cleanupFns) fn();
  cleanupFns = [];
  listeners.clear();
  coreSyncHook = null;
  currentTheme = 'light';
  initialized = false;
}
