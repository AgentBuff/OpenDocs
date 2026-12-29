// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { renderToStaticMarkup } from "react-dom/server";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import {
  THEME_LABELS,
  THEME_OPTIONS,
  ThemeProvider,
  ThemeRuntime,
  ThemeSwitcher,
  getNextTheme,
  normalizeThemeName,
  useTheme,
  useThemeRuntime,
  type ThemeRuntimeValue,
} from "../src/index.js";

declare global {
  // eslint-disable-next-line no-var
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

function createMemoryStorage(): Storage {
  const store = new Map<string, string>();
  return {
    get length() {
      return store.size;
    },
    clear() {
      store.clear();
    },
    getItem(key: string) {
      return store.has(key) ? (store.get(key) ?? null) : null;
    },
    key(index: number) {
      return Array.from(store.keys())[index] ?? null;
    },
    removeItem(key: string) {
      store.delete(key);
    },
    setItem(key: string, value: string) {
      store.set(key, String(value));
    },
  };
}

function ThemeProbe() {
  const theme = useTheme();
  return <output>{`${theme.theme}:${theme.mode}:${theme.density}`}</output>;
}

function RuntimeProbe({ onCapture }: { onCapture?: (value: ThemeRuntimeValue) => void }) {
  const runtime = useThemeRuntime();
  onCapture?.(runtime);
  return <output>{`${runtime.theme}:${runtime.mode}:${runtime.density}:${runtime.themeLabel}:${runtime.themes.length}`}</output>;
}

describe("theme provider contract", () => {
  it("exposes the canonical dark skin and independent density", () => {
    const markup = renderToStaticMarkup(
      <ThemeProvider theme="office-dark" density="compact">
        <ThemeProbe />
      </ThemeProvider>,
    );

    expect(markup).toContain('class="oo-theme-root oo-theme--office-dark oo-theme--dark"');
    expect(markup).toContain('data-theme="dark"');
    expect(markup).toContain('data-skin="dark"');
    expect(markup).toContain('data-density="compact"');
    expect(markup).toContain("office-dark:dark:compact");
  });

  it("exposes the light and soft skins with expected classes and skin metadata", () => {
    const lightMarkup = renderToStaticMarkup(
      <ThemeProvider theme="office-light">
        <ThemeProbe />
      </ThemeProvider>,
    );
    expect(lightMarkup).toContain('class="oo-theme-root oo-theme--office-light oo-theme--light"');
    expect(lightMarkup).toContain('data-theme="light"');
    expect(lightMarkup).toContain('data-skin="light"');
    expect(lightMarkup).toContain("office-light:light:default");

    const softMarkup = renderToStaticMarkup(
      <ThemeProvider theme="office-soft" density="comfortable">
        <ThemeProbe />
      </ThemeProvider>,
    );
    expect(softMarkup).toContain('class="oo-theme-root oo-theme--office-soft oo-theme--light oo-theme--soft"');
    expect(softMarkup).toContain('data-theme="light"');
    expect(softMarkup).toContain('data-skin="soft"');
    expect(softMarkup).toContain('data-density="comfortable"');
    expect(softMarkup).toContain("office-soft:light:comfortable");
  });

  it("provides a product-level switch boundary without coupling to document state", () => {
    const markup = renderToStaticMarkup(
      <ThemeRuntime initialTheme="office-dark" storageKey={null} density="compact">
        <RuntimeProbe />
      </ThemeRuntime>,
    );

    expect(markup).toContain('class="oo-theme-root oo-theme--office-dark oo-theme--dark"');
    expect(markup).toContain('data-theme="dark"');
    expect(markup).toContain('data-skin="dark"');
    expect(markup).toContain("office-dark:dark:compact:深邃黑:3");
  });
});

describe("3-color Alma theme helpers", () => {
  it("exports the exact 3 theme options and labels", () => {
    expect(THEME_OPTIONS).toEqual([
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
    ]);

    expect(THEME_LABELS).toEqual({
      "office-light": "纯净白",
      "office-dark": "深邃黑",
      "office-soft": "柔光暖",
    });
  });

  it("normalizes canonical, short, and legacy theme identifiers", () => {
    expect(normalizeThemeName("light")).toBe("office-light");
    expect(normalizeThemeName("office-light")).toBe("office-light");
    expect(normalizeThemeName("pearl")).toBe("office-light");

    expect(normalizeThemeName("dark")).toBe("office-dark");
    expect(normalizeThemeName("office-dark")).toBe("office-dark");
    expect(normalizeThemeName("bluebuff")).toBe("office-dark");

    expect(normalizeThemeName("soft")).toBe("office-soft");
    expect(normalizeThemeName("office-soft")).toBe("office-soft");
    expect(normalizeThemeName("mint")).toBe("office-soft");

    expect(normalizeThemeName(null)).toBe("office-light");
    expect(normalizeThemeName(undefined)).toBe("office-light");
    expect(normalizeThemeName("unknown")).toBe("office-light");
    expect(normalizeThemeName("unknown", "office-soft")).toBe("office-soft");
    expect(normalizeThemeName(null, "office-dark")).toBe("office-dark");
  });

  it("cycles across all 3 themes in order", () => {
    expect(getNextTheme("office-light")).toBe("office-dark");
    expect(getNextTheme("office-dark")).toBe("office-soft");
    expect(getNextTheme("office-soft")).toBe("office-light");
  });
});

describe("ThemeRuntime client behavior & ThemeSwitcher", () => {
  let host: HTMLDivElement;
  let root: Root;
  let storage: Storage;
  let originalStorageDescriptor: PropertyDescriptor | undefined;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    storage = createMemoryStorage();
    originalStorageDescriptor = Object.getOwnPropertyDescriptor(window, "localStorage");
    Object.defineProperty(window, "localStorage", {
      value: storage,
      configurable: true,
      writable: true,
    });
    delete document.documentElement.dataset.theme;
    delete document.documentElement.dataset.ooTheme;
    document.documentElement.classList.remove("dark");
    document.documentElement.style.colorScheme = "";
    host = document.createElement("div");
    document.body.appendChild(host);
    root = createRoot(host);
  });

  afterEach(() => {
    act(() => root.unmount());
    host.remove();
    if (originalStorageDescriptor) {
      Object.defineProperty(window, "localStorage", originalStorageDescriptor);
    }
  });

  it("normalizes stored preferences, syncs documentElement, cycles themes, and listens to storage events", () => {
    storage.setItem("test.theme", "mint");
    const captured: { current: ThemeRuntimeValue | null } = { current: null };

    act(() => {
      root.render(
        <ThemeRuntime storageKey="test.theme">
          <RuntimeProbe onCapture={(value) => { captured.current = value; }} />
        </ThemeRuntime>,
      );
    });

    expect(captured.current?.theme).toBe("office-soft");
    expect(captured.current?.themeLabel).toBe("柔光暖");
    expect(document.documentElement.dataset.theme).toBe("soft");
    expect(document.documentElement.dataset.ooTheme).toBe("office-soft");
    expect(document.documentElement.classList.contains("dark")).toBe(false);
    expect(document.documentElement.style.colorScheme).toBe("light");

    // Cycle: office-soft -> office-light -> office-dark -> office-soft
    act(() => captured.current!.toggleTheme());
    expect(captured.current?.theme).toBe("office-light");
    expect(storage.getItem("test.theme")).toBe("office-light");
    expect(document.documentElement.dataset.theme).toBe("light");
    expect(document.documentElement.dataset.ooTheme).toBe("office-light");
    expect(document.documentElement.classList.contains("dark")).toBe(false);

    act(() => captured.current!.toggleTheme());
    expect(captured.current?.theme).toBe("office-dark");
    expect(storage.getItem("test.theme")).toBe("office-dark");
    expect(document.documentElement.dataset.theme).toBe("dark");
    expect(document.documentElement.dataset.ooTheme).toBe("office-dark");
    expect(document.documentElement.classList.contains("dark")).toBe(true);
    expect(document.documentElement.style.colorScheme).toBe("dark");

    act(() => captured.current!.toggleTheme());
    expect(captured.current?.theme).toBe("office-soft");
    expect(document.documentElement.dataset.theme).toBe("soft");
    expect(document.documentElement.classList.contains("dark")).toBe(false);

    // Cross-tab storage sync with legacy value
    act(() => {
      window.dispatchEvent(new StorageEvent("storage", { key: "test.theme", newValue: "bluebuff" }));
    });
    expect(captured.current?.theme).toBe("office-dark");
    expect(document.documentElement.dataset.theme).toBe("dark");
    expect(document.documentElement.dataset.ooTheme).toBe("office-dark");
    expect(document.documentElement.classList.contains("dark")).toBe(true);
  });

  it("renders ThemeSwitcher trigger and dropdown, switches themes, and closes popover on select", () => {
    act(() => {
      root.render(
        <ThemeRuntime initialTheme="office-light" storageKey={null}>
          <ThemeSwitcher align="start" placement="top" compact className="custom-switcher" />
        </ThemeRuntime>,
      );
    });

    const anchor = host.querySelector<HTMLElement>(".oo-theme-switcher");
    expect(anchor?.classList.contains("custom-switcher")).toBe(true);
    expect(anchor?.classList.contains("oo-theme-switcher--compact")).toBe(true);

    const trigger = host.querySelector<HTMLButtonElement>(".oo-theme-switcher__trigger")!;
    expect(trigger).not.toBeNull();
    expect(trigger.getAttribute("title")).toBe("选择配色（当前为纯净白）");
    expect(trigger.getAttribute("aria-label")).toBe("选择配色（当前为纯净白）");
    expect(trigger.querySelector('[data-theme-icon="sun"]')).not.toBeNull();
    expect(document.querySelector(".oo-theme-switcher__menu")).toBeNull();

    // Open dropdown
    act(() => {
      trigger.click();
    });

    const menu = document.querySelector<HTMLElement>(".oo-theme-switcher__menu")!;
    expect(menu).not.toBeNull();
    const items = Array.from(menu.querySelectorAll<HTMLButtonElement>(".oo-theme-switcher__item"));
    expect(items).toHaveLength(3);
    expect(items.map((el) => el.querySelector(".oo-theme-switcher__label")?.textContent)).toEqual([
      "纯净白",
      "深邃黑",
      "柔光暖",
    ]);

    // Verify swatches and active checkmark only on office-light
    const swatches = items.map((el) => el.querySelector<HTMLElement>(".oo-theme-switcher__swatch")!);
    expect(swatches[0]?.style.background).toBe("rgb(255, 255, 255)");
    expect(swatches[1]?.style.background).toBe("rgb(24, 24, 27)");
    expect(swatches[2]?.style.background).toBe("rgb(241, 237, 228)");
    expect(items[0]?.getAttribute("aria-checked")).toBe("true");
    expect(items[0]?.querySelector(".oo-theme-switcher__check-icon")).not.toBeNull();
    expect(items[1]?.querySelector(".oo-theme-switcher__check-icon")).toBeNull();
    expect(items[2]?.querySelector(".oo-theme-switcher__check-icon")).toBeNull();

    // Select 柔光暖 (office-soft)
    act(() => {
      items[2]!.click();
    });

    expect(document.querySelector(".oo-theme-switcher__menu")).toBeNull();
    expect(trigger.getAttribute("aria-label")).toBe("选择配色（当前为柔光暖）");
    expect(trigger.getAttribute("title")).toBe("选择配色（当前为柔光暖）");
    expect(trigger.querySelector('[data-theme-icon="cloud"]')).not.toBeNull();
    expect(document.documentElement.dataset.theme).toBe("soft");
    expect(document.documentElement.dataset.ooTheme).toBe("office-soft");

    // Reopen and select 深邃黑 (office-dark)
    act(() => {
      trigger.click();
    });
    const darkItem = document.querySelector<HTMLButtonElement>('[data-theme-option="office-dark"]')!;
    act(() => {
      darkItem.click();
    });

    expect(document.querySelector(".oo-theme-switcher__menu")).toBeNull();
    expect(trigger.getAttribute("aria-label")).toBe("选择配色（当前为深邃黑）");
    expect(trigger.querySelector('[data-theme-icon="moon"]')).not.toBeNull();
    expect(document.documentElement.dataset.theme).toBe("dark");
    expect(document.documentElement.dataset.ooTheme).toBe("office-dark");
    expect(document.documentElement.classList.contains("dark")).toBe(true);
  });
});

describe("3-color Alma CSS token contract", () => {
  it("defines all three restrained Alma palettes without legacy indigo remnants", () => {
    const stylesDir = resolve(dirname(fileURLToPath(import.meta.url)), "../src/styles");
    const readStyle = (file: string) => readFileSync(resolve(stylesDir, file), "utf8");

    const themeCss = readStyle("theme.css");
    const buttonCss = readStyle("button.css");
    const overlayCss = readStyle("overlay.css");
    const controlsCss = readStyle("controls.css");
    const componentsCss = readStyle("components.css");

    expect(themeCss).toContain(".oo-theme--office-light");
    expect(themeCss).toContain(".oo-theme--office-dark");
    expect(themeCss).toContain(".oo-theme--office-soft");
    expect(themeCss).toContain(".oo-theme--soft");

    // Key Alma palette tokens
    expect(themeCss).toContain("--oo-color-accent: #18181b;");
    expect(themeCss).toContain("--oo-color-accent: #f4f4f5;");
    expect(themeCss).toContain("--oo-color-text-inverse: #111113;");
    expect(themeCss).toContain("--oo-color-canvas: #f1ede4;");
    expect(themeCss).toContain("--oo-color-accent: #38322b;");
    expect(themeCss).toContain("--oo-color-brand-plate-start:");
    expect(themeCss).toContain("--oo-color-paper:");
    expect(themeCss).toContain("--oo-color-editor-bg:");

    // No legacy indigo accent remnants
    expect(themeCss).not.toContain("#4f5ee8");
    expect(overlayCss).not.toContain("#4f5ee8");
    expect(overlayCss).not.toContain("rgba(79, 94, 232");
    expect(controlsCss).not.toContain("#4f5ee8");

    // Matte button + ThemeSwitcher styling present
    expect(buttonCss).toContain("box-shadow: none;");
    expect(componentsCss).toContain(".oo-theme-switcher");
    expect(componentsCss).toContain(".oo-theme-switcher__menu");
  });
});
