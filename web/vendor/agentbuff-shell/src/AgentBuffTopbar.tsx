import React, { useEffect, useRef, useState } from 'react';
import {
  ExternalLink,
  LogOut,
  PanelLeft,
  Search,
  Settings,
  User as UserIcon,
} from 'lucide-react';
import { ProductSwitcher } from './ProductSwitcher.js';
import {
  resolveProductUrl,
  type ProductCode,
  type ProductDefinition,
  type ResolveProductUrlOptions,
} from './products.js';
import { TenantSwitcher, type TenantOption } from './TenantSwitcher.js';
import { ThemeSwitcher } from './ThemeSwitcher.js';
import { useAgentBuffTheme } from './useTheme.js';

export interface ShellUser {
  name: string;
  email?: string;
  role?: string;
  avatarUrl?: string;
}

export interface UserMenuAction {
  id: string;
  label: string;
  icon?: React.ReactNode;
  danger?: boolean;
  onSelect: () => void;
}

export interface AgentBuffTopbarProps {
  /** Currently active AgentBuff product. */
  currentProduct: ProductCode;
  /** Optional list of products enabled for the active tenant in Core. */
  enabledProducts?: readonly ProductCode[];
  /** Custom product navigation handler. */
  onSelectProduct?: (product: ProductDefinition, url: string) => void;
  /** Tenant / workspace list; switcher renders whenever provided and non-empty. */
  tenants?: readonly TenantOption[];
  activeTenantId?: string;
  onSelectTenant?: (tenant: TenantOption) => void;
  onManageTenants?: () => void;
  /** Optional sidebar collapse button. */
  showSidebarToggle?: boolean;
  sidebarCollapsed?: boolean;
  onToggleSidebar?: () => void;
  /** Optional center slot (breadcrumbs, document title, view switcher). */
  centerSlot?: React.ReactNode;
  /** Command palette trigger callback (`⌘K`). */
  onOpenCommandPalette?: () => void;
  /** Hide the `⌘K` search button if desired. */
  hideCommandTrigger?: boolean;
  /** Optional notification / approval center slot. */
  notificationSlot?: React.ReactNode;
  /** Optional extra right-side toolbar buttons. */
  extraActions?: React.ReactNode;
  /** Hide theme switcher if desired. */
  hideThemeSwitcher?: boolean;
  /** Signed-in user info for the profile menu. */
  user?: ShellUser | null;
  /** Extra menu items inside user dropdown. */
  userMenuActions?: readonly UserMenuAction[];
  /** Sign out handler. */
  onSignOut?: () => void;
  /** Custom Core console handler (defaults to navigating to Core). */
  onOpenCoreConsole?: () => void;
  /** URL resolver options passed to ProductSwitcher, TenantSwitcher, and Core link. */
  urlOptions?: ResolveProductUrlOptions;
  className?: string;
}

export const AgentBuffTopbar: React.FC<AgentBuffTopbarProps> = ({
  currentProduct,
  enabledProducts,
  onSelectProduct,
  tenants,
  activeTenantId,
  onSelectTenant,
  onManageTenants,
  showSidebarToggle = false,
  sidebarCollapsed = false,
  onToggleSidebar,
  centerSlot,
  onOpenCommandPalette,
  hideCommandTrigger = false,
  notificationSlot,
  extraActions,
  hideThemeSwitcher = false,
  user,
  userMenuActions,
  onSignOut,
  onOpenCoreConsole,
  urlOptions,
  className,
}) => {
  const [userMenuOpen, setUserMenuOpen] = useState(false);
  const userMenuRef = useRef<HTMLDivElement>(null);
  const { theme } = useAgentBuffTheme();

  useEffect(() => {
    if (!userMenuOpen) return;
    const onPointerDown = (e: MouseEvent) => {
      if (userMenuRef.current && !userMenuRef.current.contains(e.target as Node)) {
        setUserMenuOpen(false);
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setUserMenuOpen(false);
    };
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [userMenuOpen]);

  const handleOpenCore = () => {
    setUserMenuOpen(false);
    if (onOpenCoreConsole) {
      onOpenCoreConsole();
      return;
    }
    if (typeof window !== 'undefined') {
      const url = resolveProductUrl('core', {
        ...urlOptions,
        tenantId: activeTenantId,
        theme,
      });
      window.location.assign(url);
    }
  };

  const initials = user?.name?.trim().slice(0, 1).toUpperCase();

  return (
    <header className={`ab-topbar ${className ?? ''}`.trim()}>
      <div className="ab-topbar-left">
        {showSidebarToggle && (
          <button
            type="button"
            className="ab-icon-btn"
            aria-label={sidebarCollapsed ? '展开侧栏' : '收起侧栏'}
            title={sidebarCollapsed ? '展开侧栏' : '收起侧栏'}
            onClick={onToggleSidebar}
          >
            <PanelLeft size={16} />
          </button>
        )}

        <ProductSwitcher
          currentProduct={currentProduct}
          enabledProducts={enabledProducts}
          tenantId={activeTenantId}
          onSelectProduct={onSelectProduct}
          urlOptions={urlOptions}
        />

        {tenants && tenants.length > 0 && (
          <>
            <span className="ab-topbar-divider" aria-hidden="true" />
            <TenantSwitcher
              tenants={tenants}
              activeTenantId={activeTenantId}
              onSelectTenant={onSelectTenant}
              onManageTenants={onManageTenants}
              urlOptions={urlOptions}
            />
          </>
        )}
      </div>

      {centerSlot && <div className="ab-topbar-center">{centerSlot}</div>}

      <div className="ab-topbar-right">
        {!hideCommandTrigger && onOpenCommandPalette && (
          <button
            type="button"
            className="ab-cmd-trigger"
            onClick={onOpenCommandPalette}
            aria-label="打开全局命令面板 (⌘K)"
          >
            <Search size={14} />
            <span className="ab-cmd-trigger-text">搜索</span>
            <kbd className="ab-kbd">⌘K</kbd>
          </button>
        )}

        {extraActions}
        {notificationSlot}
        {!hideThemeSwitcher && <ThemeSwitcher variant="popover" />}

        {user && (
          <div ref={userMenuRef} className="ab-switcher">
            <button
              type="button"
              className="ab-avatar-btn"
              aria-haspopup="menu"
              aria-expanded={userMenuOpen}
              aria-label={`账号菜单：${user.name}`}
              onClick={() => setUserMenuOpen((v) => !v)}
            >
              {user.avatarUrl ? (
                <img src={user.avatarUrl} alt={user.name} className="ab-avatar-img" />
              ) : (
                <span className="ab-avatar-fallback">
                  {initials || <UserIcon size={14} />}
                </span>
              )}
            </button>

            {userMenuOpen && (
              <div
                className="ab-popover ab-popover--right ab-user-menu"
                role="menu"
                aria-label="用户菜单"
              >
                <div className="ab-user-profile-head">
                  <div className="ab-user-profile-name">{user.name}</div>
                  {user.email && <div className="ab-user-profile-email">{user.email}</div>}
                  {user.role && <span className="ab-tenant-role-pill">{user.role}</span>}
                </div>

                <div className="ab-menu-divider" />

                <div className="ab-menu-list">
                  {userMenuActions?.map((action) => (
                    <button
                      key={action.id}
                      type="button"
                      role="menuitem"
                      className={`ab-menu-item ${action.danger ? 'is-danger' : ''}`}
                      onClick={() => {
                        setUserMenuOpen(false);
                        action.onSelect();
                      }}
                    >
                      {action.icon}
                      <span>{action.label}</span>
                    </button>
                  ))}

                  {currentProduct !== 'core' && (
                    <button
                      type="button"
                      role="menuitem"
                      className="ab-menu-item"
                      onClick={handleOpenCore}
                    >
                      <Settings size={14} />
                      <span>平台控制台 (Core)</span>
                      <ExternalLink size={12} className="ab-menu-item-right" />
                    </button>
                  )}

                  {onSignOut && (
                    <>
                      <div className="ab-menu-divider" />
                      <button
                        type="button"
                        role="menuitem"
                        className="ab-menu-item is-danger"
                        onClick={() => {
                          setUserMenuOpen(false);
                          onSignOut();
                        }}
                      >
                        <LogOut size={14} />
                        <span>退出登录</span>
                      </button>
                    </>
                  )}
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </header>
  );
};
