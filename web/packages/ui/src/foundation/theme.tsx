import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useState,
  type HTMLAttributes,
  type ReactNode,
} from "react";
import { cx } from "../shared/cx.js";

/** Built-in Open Office 3-color Alma product skins. Mode is derived from the skin. */
export type ThemeName = "office-light" | "office-dark" | "office-soft";
export type ThemeMode = "light" | "dark";
export type ThemeShortKey = "light" | "dark" | "soft";
export type ThemeDensity = "compact" | "default" | "comfortable";

export interface ThemeOption {
  readonly id: ThemeName;
  readonly key: ThemeShortKey;
  readonly label: string;
  readonly description: string;
  readonly mode: ThemeMode;
  readonly swatch: string;
  readonly swatchBorder: string;
}

export const THEME_OPTIONS: readonly ThemeOption[] = [
  {
    id: "office-light",
    key: "light",
    label: "纯净白",
    description: "纯白舞台与曜石黑控件",
    mode: "light",
    swatch: "#ffffff",
    swatchBorder: "#d4d4d8",
  },
  {
    id: "office-dark",
    key: "dark",
    label: "深邃黑",
    description: "中性哑光黑与高对比白",
    mode: "dark",
    swatch: "#18181b",
    swatchBorder: "#52525b",
  },
  {
    id: "office-soft",
    key: "soft",
    label: "柔光暖",
    description: "低眩光暖宣纸护眼配色",
    mode: "light",
    swatch: "#f1ede4",
    swatchBorder: "#c9c0b0",
  },
] as const;

export const THEME_LABELS: Record<ThemeName, string> = {
  "office-light": "纯净白",
  "office-dark": "深邃黑",
  "office-soft": "柔光暖",
};

export function normalizeThemeName(
  value: string | null | undefined,
  fallback: ThemeName = "office-light",
): ThemeName {
  const normalized = value?.trim().toLowerCase();
  if (normalized === "light" || normalized === "office-light" || normalized === "pearl") {
    return "office-light";
  }
  if (normalized === "dark" || normalized === "office-dark" || normalized === "bluebuff") {
    return "office-dark";
  }
  if (normalized === "soft" || normalized === "office-soft" || normalized === "mint") {
    return "office-soft";
  }
  return fallback;
}

export function getNextTheme(current: ThemeName): ThemeName {
  if (current === "office-light") return "office-dark";
  if (current === "office-dark") return "office-soft";
  return "office-light";
}

function themeMode(theme: ThemeName): ThemeMode {
  return theme === "office-dark" ? "dark" : "light";
}

function getThemeShortKey(theme: ThemeName): ThemeShortKey {
  if (theme === "office-dark") return "dark";
  if (theme === "office-soft") return "soft";
  return "light";
}

export interface ThemeProviderProps extends HTMLAttributes<HTMLDivElement> {
  /** Skin name. */
  theme?: ThemeName;
  /** Optional mode override for a product skin. */
  mode?: ThemeMode;
  /** Density is intentionally independent from color theme. */
  density?: ThemeDensity;
  children: ReactNode;
}

export interface ThemeContextValue {
  theme: ThemeName;
  mode: ThemeMode;
  density: ThemeDensity;
}

/**
 * Product-level theme state.  The renderer remains responsible only for
 * mounting a skin; persistence and switching live in this small runtime
 * boundary so document/artifact models never need to know about UI theme.
 */
export interface ThemeRuntimeValue extends ThemeContextValue {
  setTheme: (theme: ThemeName) => void;
  toggleTheme: () => void;
  themes: readonly ThemeOption[];
  themeLabel: string;
}

export interface ThemeRuntimeProps extends Omit<ThemeProviderProps, "theme"> {
  /** Theme used when there is no saved preference. */
  initialTheme?: ThemeName;
  /** Set to null to make the runtime session-only. */
  storageKey?: string | null;
}

const ThemeContext = createContext<ThemeContextValue>({
  theme: "office-light",
  mode: "light",
  density: "default",
});

const ThemeRuntimeContext = createContext<ThemeRuntimeValue | null>(null);

/** Provides a scoped theme and density through DOM attributes and context. */
export function ThemeProvider({
  theme = "office-light",
  mode,
  density = "default",
  className,
  children,
  ...props
}: ThemeProviderProps) {
  const resolvedMode = mode ?? themeMode(theme);
  const themeShortKey = getThemeShortKey(theme);
  const value = useMemo<ThemeContextValue>(
    () => ({ theme, mode: resolvedMode, density }),
    [theme, resolvedMode, density],
  );

  return (
    <ThemeContext.Provider value={value}>
      <div
        {...props}
        className={cx(
          "oo-theme-root",
          `oo-theme--${theme}`,
          `oo-theme--${resolvedMode}`,
          theme === "office-soft" && "oo-theme--soft",
          className,
        )}
        data-theme={resolvedMode}
        data-skin={themeShortKey}
        data-density={density}
      >
        {children}
      </div>
    </ThemeContext.Provider>
  );
}

function readStoredTheme(storageKey: string | null | undefined, fallback: ThemeName): ThemeName {
  const normalizedFallback = normalizeThemeName(fallback);
  if (!storageKey || typeof window === "undefined") return normalizedFallback;
  try {
    const stored = window.localStorage.getItem(storageKey);
    return normalizeThemeName(stored, normalizedFallback);
  } catch {
    return normalizedFallback;
  }
}

/**
 * Stateful theme boundary for an application shell.  It intentionally wraps
 * the stateless ThemeProvider instead of making every component own theme
 * state.  A storage key is opt-in by contract and can be disabled for
 * embedded consumers with `null`.
 */
export function ThemeRuntime({
  initialTheme = "office-light",
  storageKey = "open-office.theme",
  children,
  ...providerProps
}: ThemeRuntimeProps) {
  const [theme, setThemeState] = useState<ThemeName>(() => readStoredTheme(storageKey, initialTheme));
  const setTheme = useCallback((next: ThemeName) => {
    const resolved = normalizeThemeName(next);
    setThemeState(resolved);
    if (!storageKey || typeof window === "undefined") return;
    try {
      window.localStorage.setItem(storageKey, resolved);
    } catch {
      // Storage can be unavailable in private/embedded contexts; the
      // in-memory runtime remains fully functional.
    }
  }, [storageKey]);
  const toggleTheme = useCallback(() => {
    setTheme(getNextTheme(theme));
  }, [setTheme, theme]);
  const mode = providerProps.mode ?? themeMode(theme);
  const themeShortKey = getThemeShortKey(theme);

  useEffect(() => {
    if (typeof document === "undefined") return;
    const root = document.documentElement;
    root.dataset.theme = themeShortKey;
    root.dataset.ooTheme = theme;
    root.classList.toggle("dark", mode === "dark");
    root.style.colorScheme = mode;
  }, [theme, themeShortKey, mode]);

  useEffect(() => {
    if (!storageKey || typeof window === "undefined") return;
    const fallback = normalizeThemeName(initialTheme);
    const onStorage = (event: StorageEvent) => {
      if (event.key === storageKey || event.key === null) {
        setThemeState(normalizeThemeName(event.newValue, fallback));
      }
    };
    window.addEventListener("storage", onStorage);
    return () => window.removeEventListener("storage", onStorage);
  }, [storageKey, initialTheme]);

  const density = providerProps.density ?? "default";
  const value = useMemo<ThemeRuntimeValue>(
    () => ({
      theme,
      mode,
      density,
      setTheme,
      toggleTheme,
      themes: THEME_OPTIONS,
      themeLabel: THEME_LABELS[theme],
    }),
    [theme, mode, density, setTheme, toggleTheme],
  );

  return (
    <ThemeProvider {...providerProps} theme={theme}>
      <ThemeRuntimeContext.Provider value={value}>{children}</ThemeRuntimeContext.Provider>
    </ThemeProvider>
  );
}

export function useTheme(): ThemeContextValue {
  return useContext(ThemeContext);
}

/** Access the application shell's switchable theme state. */
export function useThemeRuntime(): ThemeRuntimeValue {
  const value = useContext(ThemeRuntimeContext);
  if (!value) throw new Error("useThemeRuntime must be used inside ThemeRuntime");
  return value;
}
