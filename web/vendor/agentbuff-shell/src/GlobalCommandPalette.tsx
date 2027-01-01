import React, { useEffect, useMemo, useRef, useState } from 'react';
import { ArrowRight, Command, CornerDownLeft, Palette, Search, X } from 'lucide-react';
import { THEME_OPTIONS, setTheme } from '@agentbuff/tokens';
import { ProductLogo } from './ProductLogo.js';
import {
  PRODUCTS,
  resolveProductUrl,
  type ProductCode,
  type ResolveProductUrlOptions,
} from './products.js';
import { useAgentBuffTheme } from './useTheme.js';

export interface CommandItem {
  id: string;
  label: string;
  description?: string;
  group?: string;
  keywords?: readonly string[];
  shortcut?: string;
  icon?: React.ReactNode;
  onSelect: () => void;
}

export interface GlobalCommandPaletteProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  /** Current product code (used to mark current app and filter cross-product jumps). */
  currentProduct: ProductCode;
  /** Current app routes and actions. */
  items?: readonly CommandItem[];
  /** Optional custom async or sync federated search provider. */
  searchProvider?: (query: string) => Promise<CommandItem[]> | CommandItem[];
  /** Active tenant ID for cross-product links. */
  tenantId?: string;
  /** Enabled products for the current tenant. */
  enabledProducts?: readonly ProductCode[];
  /** URL resolver options for cross-product navigation. */
  urlOptions?: ResolveProductUrlOptions;
  /** Enable global Cmd+K / Ctrl+K keyboard shortcut. Defaults to `true`. */
  enableShortcut?: boolean;
  /** Placeholder text in the search input. */
  placeholder?: string;
}

export const GlobalCommandPalette: React.FC<GlobalCommandPaletteProps> = ({
  open,
  onOpenChange,
  currentProduct,
  items = [],
  searchProvider,
  tenantId,
  enabledProducts,
  urlOptions,
  enableShortcut = true,
  placeholder = '搜索页面、跨产品应用或快捷命令...',
}) => {
  const [query, setQuery] = useState('');
  const [providerItems, setProviderItems] = useState<CommandItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);
  const { theme } = useAgentBuffTheme();

  // Global Cmd+K / Ctrl+K binding
  useEffect(() => {
    if (!enableShortcut) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        onOpenChange(!open);
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [enableShortcut, open, onOpenChange]);

  // Focus input when opened
  useEffect(() => {
    if (!open) {
      setQuery('');
      setProviderItems([]);
      setActiveIndex(0);
      return;
    }
    const id = window.requestAnimationFrame(() => inputRef.current?.focus());
    return () => window.cancelAnimationFrame(id);
  }, [open]);

  // Async custom provider search
  useEffect(() => {
    if (!open || !searchProvider) {
      setProviderItems([]);
      return;
    }
    let cancelled = false;
    const run = async () => {
      setLoading(true);
      try {
        const res = await searchProvider(query);
        if (!cancelled) setProviderItems(res);
      } catch {
        if (!cancelled) setProviderItems([]);
      } finally {
        if (!cancelled) setLoading(false);
      }
    };
    const timer = window.setTimeout(() => {
      void run();
    }, 80);
    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [open, query, searchProvider]);

  const builtinProductItems = useMemo<CommandItem[]>(() => {
    return PRODUCTS.filter(
      (p) => !enabledProducts || enabledProducts.includes(p.code) || p.code === currentProduct,
    ).map((p) => ({
      id: `product:${p.code}`,
      label: p.code === currentProduct ? `${p.name}（当前）` : `切换到 ${p.name}`,
      description: `${p.tagline} · ${p.description}`,
      group: 'AgentBuff 套件',
      keywords: [p.code, p.shortName, p.tagline, p.description],
      icon: <ProductLogo code={p.code} size={16} />,
      onSelect: () => {
        if (p.code === currentProduct) return;
        const url = resolveProductUrl(p.code, { ...urlOptions, tenantId, theme });
        if (typeof window !== 'undefined') window.location.assign(url);
      },
    }));
  }, [currentProduct, enabledProducts, tenantId, theme, urlOptions]);

  const themeItems = useMemo<CommandItem[]>(() => {
    return THEME_OPTIONS.map((t) => ({
      id: `theme:${t.id}`,
      label: `外观主题：${t.label}`,
      description: t.description,
      group: '外观与偏好',
      keywords: ['theme', '主题', t.id, t.label, t.labelEn],
      icon: <Palette size={15} />,
      onSelect: () => setTheme(t.id),
    }));
  }, []);

  const allFiltered = useMemo(() => {
    const combined = [...items, ...providerItems, ...builtinProductItems, ...themeItems];
    const q = query.trim().toLowerCase();
    if (!q) return combined;
    return combined.filter((item) => {
      const hay = [item.label, item.description ?? '', item.group ?? '', ...(item.keywords ?? [])]
        .join(' ')
        .toLowerCase();
      return hay.includes(q);
    });
  }, [items, providerItems, builtinProductItems, themeItems, query]);

  // Group items preserving order
  const groups = useMemo(() => {
    const map = new Map<string, CommandItem[]>();
    for (const item of allFiltered) {
      const key = item.group ?? '当前应用';
      const list = map.get(key) ?? [];
      list.push(item);
      map.set(key, list);
    }
    return Array.from(map.entries());
  }, [allFiltered]);

  useEffect(() => {
    setActiveIndex(0);
  }, [query, allFiltered.length]);

  if (!open) return null;

  const executeItem = (item: CommandItem) => {
    onOpenChange(false);
    item.onSelect();
  };

  const handleKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === 'Escape') {
      e.preventDefault();
      onOpenChange(false);
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      setActiveIndex((prev) => (allFiltered.length ? (prev + 1) % allFiltered.length : 0));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setActiveIndex((prev) =>
        allFiltered.length ? (prev - 1 + allFiltered.length) % allFiltered.length : 0,
      );
    } else if (e.key === 'Enter') {
      e.preventDefault();
      const target = allFiltered[activeIndex];
      if (target) executeItem(target);
    }
  };

  let flatIdx = -1;

  return (
    <div
      className="ab-modal-backdrop ab-cmd-backdrop"
      role="presentation"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onOpenChange(false);
      }}
    >
      <div
        className="ab-cmd-dialog"
        role="dialog"
        aria-modal="true"
        aria-label="全局命令面板"
        onKeyDown={handleKeyDown}
      >
        <div className="ab-cmd-input-row">
          <Search size={16} className="ab-cmd-search-icon" />
          <input
            ref={inputRef}
            type="text"
            className="ab-cmd-input"
            placeholder={placeholder}
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          {query && (
            <button
              type="button"
              className="ab-icon-btn ab-icon-btn--xs"
              aria-label="清空搜索"
              onClick={() => setQuery('')}
            >
              <X size={13} />
            </button>
          )}
          <kbd className="ab-kbd">ESC</kbd>
        </div>

        <div className="ab-cmd-body">
          {loading && <div className="ab-cmd-status">正在搜索跨产品结果...</div>}
          {!loading && allFiltered.length === 0 && (
            <div className="ab-cmd-empty">
              <Command size={18} />
              <span>没有匹配「{query}」的页面或命令</span>
            </div>
          )}

          {groups.map(([groupName, groupItems]) => (
            <div key={groupName} className="ab-cmd-group">
              <div className="ab-cmd-group-title">{groupName}</div>
              {groupItems.map((item) => {
                flatIdx += 1;
                const idx = flatIdx;
                const isActive = idx === activeIndex;
                return (
                  <button
                    key={item.id}
                    type="button"
                    className={`ab-cmd-item ${isActive ? 'is-active' : ''}`}
                    onMouseEnter={() => setActiveIndex(idx)}
                    onClick={() => executeItem(item)}
                  >
                    <span className="ab-cmd-item-icon">
                      {item.icon ?? <ArrowRight size={14} />}
                    </span>
                    <span className="ab-cmd-item-content">
                      <span className="ab-cmd-item-label">{item.label}</span>
                      {item.description && (
                        <span className="ab-cmd-item-desc">{item.description}</span>
                      )}
                    </span>
                    {item.shortcut ? (
                      <kbd className="ab-kbd">{item.shortcut}</kbd>
                    ) : isActive ? (
                      <CornerDownLeft size={13} className="ab-cmd-enter-icon" />
                    ) : null}
                  </button>
                );
              })}
            </div>
          ))}
        </div>

        <div className="ab-cmd-footer">
          <span>↑↓ 选择</span>
          <span>↵ 执行</span>
          <span>ESC 关闭</span>
        </div>
      </div>
    </div>
  );
};
