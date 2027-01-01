import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Building2, Check, ChevronDown, Search, Settings2 } from 'lucide-react';
import { resolveProductUrl, type ResolveProductUrlOptions } from './products.js';
import { useAgentBuffTheme } from './useTheme.js';

export interface TenantOption {
  id: string;
  name: string;
  slug?: string;
  role?: string;
  plan?: string;
  avatarText?: string;
}

export interface TenantSwitcherProps {
  tenants: readonly TenantOption[];
  activeTenantId?: string;
  onSelectTenant?: (tenant: TenantOption) => void;
  /** Optional click handler for managing workspaces in Core. */
  onManageTenants?: () => void;
  /** Optional URL resolver options for the "管理工作区" Core link. */
  urlOptions?: ResolveProductUrlOptions;
  /** Placeholder when no tenant is selected. */
  placeholder?: string;
  className?: string;
}

export const TenantSwitcher: React.FC<TenantSwitcherProps> = ({
  tenants,
  activeTenantId,
  onSelectTenant,
  onManageTenants,
  urlOptions,
  placeholder = '团队工作区',
  className,
}) => {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const rootRef = useRef<HTMLDivElement>(null);
  const { theme } = useAgentBuffTheme();

  const activeTenant = useMemo(
    () => tenants.find((t) => t.id === activeTenantId) ?? tenants[0],
    [tenants, activeTenantId],
  );

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return tenants;
    return tenants.filter(
      (t) =>
        t.name.toLowerCase().includes(q) ||
        (t.slug && t.slug.toLowerCase().includes(q)) ||
        t.id.toLowerCase().includes(q),
    );
  }, [tenants, query]);

  useEffect(() => {
    if (!open) {
      setQuery('');
      return;
    }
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

  const handleManage = () => {
    setOpen(false);
    if (onManageTenants) {
      onManageTenants();
      return;
    }
    if (typeof window !== 'undefined') {
      const url = resolveProductUrl('core', {
        ...urlOptions,
        path: '/tenants',
        tenantId: activeTenant?.id,
        theme,
      });
      window.location.assign(url);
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
        className="ab-switcher-trigger ab-tenant-trigger"
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-label={`切换工作区，当前：${activeTenant?.name ?? placeholder}`}
        onClick={() => setOpen((v) => !v)}
      >
        <span className="ab-tenant-label">{activeTenant?.name ?? placeholder}</span>
        {activeTenant?.role && <span className="ab-tenant-role-pill">{activeTenant.role}</span>}
        <ChevronDown size={14} className="ab-chevron" />
      </button>

      {open && (
        <div className="ab-popover ab-tenant-menu" role="listbox" aria-label="切换工作区">
          <div className="ab-menu-header">
            <span className="ab-menu-title">工作区 / 租户</span>
            <span className="ab-menu-badge">{tenants.length}</span>
          </div>

          {tenants.length > 5 && (
            <div className="ab-menu-search">
              <Search size={13} className="ab-menu-search-icon" />
              <input
                type="text"
                className="ab-menu-search-input"
                placeholder="搜索工作区..."
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                autoFocus
              />
            </div>
          )}

          <div className="ab-menu-list">
            {filtered.length === 0 ? (
              <div className="ab-menu-empty">未找到匹配的工作区</div>
            ) : (
              filtered.map((tenant) => {
                const isSelected = tenant.id === activeTenant?.id;
                const initials =
                  tenant.avatarText ?? tenant.name.trim().slice(0, 1).toUpperCase();
                return (
                  <button
                    key={tenant.id}
                    type="button"
                    role="option"
                    aria-selected={isSelected}
                    className={`ab-menu-item ab-tenant-item ${isSelected ? 'is-active' : ''}`}
                    onClick={() => {
                      setOpen(false);
                      onSelectTenant?.(tenant);
                    }}
                  >
                    <span className="ab-tenant-avatar">
                      {initials || <Building2 size={13} />}
                    </span>
                    <span className="ab-tenant-item-body">
                      <span className="ab-tenant-item-name">{tenant.name}</span>
                      {(tenant.slug || tenant.role) && (
                        <span className="ab-tenant-item-meta">
                          {[tenant.slug, tenant.role].filter(Boolean).join(' · ')}
                        </span>
                      )}
                    </span>
                    {isSelected && <Check size={14} className="ab-check-icon" />}
                  </button>
                );
              })
            )}
          </div>

          <div className="ab-menu-divider" />
          <div className="ab-menu-footer">
            <button type="button" className="ab-menu-item" onClick={handleManage}>
              <Settings2 size={14} />
              <span>在 Core 中管理工作区</span>
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
