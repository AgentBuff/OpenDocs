import React, { useEffect, useRef, useState } from 'react';
import { Check, ChevronDown, ExternalLink, Lock } from 'lucide-react';
import { ProductLogo } from './ProductLogo.js';
import {
  PRODUCT_MAP,
  PRODUCTS,
  resolveProductUrl,
  type ProductCode,
  type ProductDefinition,
  type ResolveProductUrlOptions,
} from './products.js';
import { useAgentBuffTheme } from './useTheme.js';

export interface ProductSwitcherProps {
  /** Currently active product. */
  currentProduct: ProductCode;
  /** Optional list of products enabled for the active tenant in Core. Defaults to all 6 enabled. */
  enabledProducts?: readonly ProductCode[];
  /** Active tenant ID carried over when switching products. */
  tenantId?: string;
  /** Custom navigation handler; if omitted, navigates via `resolveProductUrl`. */
  onSelectProduct?: (product: ProductDefinition, url: string) => void;
  /** Optional URL resolver overrides (gateway origin, dev ports, mode). */
  urlOptions?: ResolveProductUrlOptions;
  /** Whether to open other products in a new tab. Defaults to `false` (same-window unified suite feel). */
  openInNewTab?: boolean;
  /** Compact mode hides the short name text. */
  compact?: boolean;
  className?: string;
}

export const ProductSwitcher: React.FC<ProductSwitcherProps> = ({
  currentProduct,
  enabledProducts,
  tenantId,
  onSelectProduct,
  urlOptions,
  openInNewTab = false,
  compact = false,
  className,
}) => {
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const { theme } = useAgentBuffTheme();
  const active = PRODUCT_MAP[currentProduct];

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  const isEnabled = (code: ProductCode) =>
    !enabledProducts || enabledProducts.includes(code) || code === currentProduct;

  const handleSelect = (product: ProductDefinition) => {
    if (!isEnabled(product.code)) return;
    setOpen(false);
    if (product.code === currentProduct) return;

    const url = resolveProductUrl(product.code, {
      ...urlOptions,
      tenantId,
      theme,
    });

    if (onSelectProduct) {
      onSelectProduct(product, url);
      return;
    }

    if (typeof window !== 'undefined') {
      if (openInNewTab) {
        window.open(url, '_blank', 'noopener');
      } else {
        window.location.assign(url);
      }
    }
  };

  return (
    <div
      ref={rootRef}
      className={`ab-switcher ${className ?? ''}`.trim()}
      data-open={open || undefined}
    >
      <button
        type="button"
        className="ab-switcher-trigger ab-product-trigger"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={`切换应用，当前：${active.name}`}
        onClick={() => setOpen((v) => !v)}
      >
        <ProductLogo code={active.code} size={20} className="ab-product-mark" />
        {!compact && <span className="ab-product-name">{active.shortName}</span>}
        <ChevronDown size={14} className="ab-chevron" />
      </button>

      {open && (
        <div className="ab-popover ab-product-menu" role="menu" aria-label="AgentBuff 套件">
          <div className="ab-menu-header">
            <span className="ab-menu-title">AgentBuff 套件</span>
            <span className="ab-menu-badge">6 产品</span>
          </div>

          <div className="ab-menu-list">
            {PRODUCTS.map((product) => {
              const enabled = isEnabled(product.code);
              const isCurrent = product.code === currentProduct;
              return (
                <button
                  key={product.code}
                  type="button"
                  role="menuitem"
                  disabled={!enabled}
                  className={`ab-product-item ${isCurrent ? 'is-active' : ''}`}
                  onClick={() => handleSelect(product)}
                >
                  <span
                    className="ab-product-item-icon"
                    style={{ ['--ab-item-accent' as string]: product.accent }}
                  >
                    <ProductLogo code={product.code} size={20} />
                  </span>
                  <span className="ab-product-item-body">
                    <span className="ab-product-item-top">
                      <span className="ab-product-item-name">{product.shortName}</span>
                      <span className="ab-product-item-tag">{product.tagline}</span>
                    </span>
                    <span className="ab-product-item-desc">{product.description}</span>
                  </span>
                  <span className="ab-product-item-trailing">
                    {isCurrent ? (
                      <Check size={14} className="ab-check-icon" />
                    ) : !enabled ? (
                      <span className="ab-locked-pill" title="当前租户未开通">
                        <Lock size={11} /> 未开通
                      </span>
                    ) : openInNewTab ? (
                      <ExternalLink size={13} className="ab-ext-icon" />
                    ) : null}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
};
