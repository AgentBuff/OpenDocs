import React, { useState } from 'react';
import { AgentBuffTopbar, type AgentBuffTopbarProps } from './AgentBuffTopbar.js';
import { AgentContextDrawer, type AgentContextDrawerProps } from './AgentContextDrawer.js';
import {
  GlobalCommandPalette,
  type CommandItem,
  type GlobalCommandPaletteProps,
} from './GlobalCommandPalette.js';

export interface ShellNavItem {
  id: string;
  label: string;
  icon?: React.ReactNode;
  badge?: React.ReactNode;
  active?: boolean;
  disabled?: boolean;
  onClick?: () => void;
  href?: string;
}

export interface ShellNavSection {
  id: string;
  title?: string;
  items: readonly ShellNavItem[];
}

export interface AgentBuffShellProps
  extends Omit<AgentBuffTopbarProps, 'onOpenCommandPalette' | 'showSidebarToggle'> {
  /** Main page content rendered inside the Quiet content plane. */
  children: React.ReactNode;
  /** Declarative navigation sections for the calm sidebar. */
  navSections?: readonly ShellNavSection[];
  /** Optional top header inside the sidebar (e.g. "+ 新建对话" primary CTA). */
  sidebarHeader?: React.ReactNode;
  /** Optional custom sidebar body (overrides `navSections` when provided). */
  sidebar?: React.ReactNode;
  /** Optional footer pinned at the bottom of the sidebar. */
  sidebarFooter?: React.ReactNode;
  /** Hide the sidebar completely (e.g. full-bleed canvas or editor). */
  hideSidebar?: boolean;
  /** Hide the topbar completely (e.g. embedded iframe mode). */
  hideTopbar?: boolean;
  /** Controlled sidebar collapsed state. */
  sidebarCollapsed?: boolean;
  /** Controlled sidebar collapse change handler. */
  onSidebarCollapsedChange?: (collapsed: boolean) => void;
  /** Subtle rounded top-left corner on the content plane (Quiet calm inset feel). Defaults to `true`. */
  insetStage?: boolean;
  /** Optional current-app items for the built-in `⌘K` Command Palette. */
  commandItems?: readonly CommandItem[];
  /** Optional async federated search provider for `⌘K`. */
  commandSearchProvider?: GlobalCommandPaletteProps['searchProvider'];
  /** Optional props for the built-in `<AgentContextDrawer />`. Set `false` to disable. */
  agentDrawer?: AgentContextDrawerProps | false;
  /** Optional className for the content plane. */
  stageClassName?: string;
}

/**
 * Unified Quiet-inspired AgentBuff Application Shell:
 * - 48px calm topbar directly on `--ab-bg-canvas`
 * - Borderless calm sidebar directly on `--ab-bg-canvas` (228px / 60px collapsed)
 * - Crisp flat content plane (`--ab-bg-stage`) with single left edge shadow (`--ab-shadow-plane`)
 * - Built-in `⌘K` GlobalCommandPalette + optional right-side `<AgentContextDrawer />`
 */
export const AgentBuffShell: React.FC<AgentBuffShellProps> = ({
  children,
  navSections,
  sidebarHeader,
  sidebar,
  sidebarFooter,
  hideSidebar = false,
  hideTopbar = false,
  sidebarCollapsed: controlledCollapsed,
  onSidebarCollapsedChange,
  insetStage = true,
  commandItems,
  commandSearchProvider,
  agentDrawer,
  stageClassName,
  className,
  ...topbarProps
}) => {
  const [internalCollapsed, setInternalCollapsed] = useState(
    () => typeof window !== 'undefined' && window.innerWidth <= 768,
  );
  const [commandOpen, setCommandOpen] = useState(false);

  const collapsed = controlledCollapsed ?? internalCollapsed;
  const toggleSidebar = () => {
    const next = !collapsed;
    if (controlledCollapsed === undefined) setInternalCollapsed(next);
    onSidebarCollapsedChange?.(next);
  };

  const hasSidebar = !hideSidebar && Boolean(sidebar || navSections?.length || sidebarHeader || sidebarFooter);

  return (
    <div
      className={`ab-shell ${collapsed ? 'is-sidebar-collapsed' : ''} ${className ?? ''}`.trim()}
    >
      {!hideTopbar && (
        <AgentBuffTopbar
          {...topbarProps}
          showSidebarToggle={hasSidebar}
          sidebarCollapsed={collapsed}
          onToggleSidebar={toggleSidebar}
          onOpenCommandPalette={() => setCommandOpen(true)}
        />
      )}

      <div className="ab-shell-body">
        {hasSidebar && (
          <aside
            className={`ab-sidebar ${collapsed ? 'is-collapsed' : ''}`}
            aria-label="主导航"
          >
            {sidebarHeader && <div className="ab-sidebar-header">{sidebarHeader}</div>}

            <div className="ab-sidebar-scroll">
              {sidebar ??
                navSections?.map((section) => (
                  <div key={section.id} className="ab-nav-section">
                    {section.title && !collapsed && (
                      <div className="ab-nav-section-title">{section.title}</div>
                    )}
                    <div className="ab-nav-list">
                      {section.items.map((item) => {
                        const content = (
                          <>
                            {item.icon && <span className="ab-nav-icon">{item.icon}</span>}
                            {!collapsed && <span className="ab-nav-label">{item.label}</span>}
                            {!collapsed && item.badge !== undefined && (
                              <span className="ab-nav-badge">{item.badge}</span>
                            )}
                          </>
                        );
                        if (item.href) {
                          return (
                            <a
                              key={item.id}
                              href={item.href}
                              className={`ab-nav-item ${item.active ? 'is-active' : ''}`}
                              title={collapsed ? item.label : undefined}
                              aria-current={item.active ? 'page' : undefined}
                            >
                              {content}
                            </a>
                          );
                        }
                        return (
                          <button
                            key={item.id}
                            type="button"
                            disabled={item.disabled}
                            className={`ab-nav-item ${item.active ? 'is-active' : ''}`}
                            title={collapsed ? item.label : undefined}
                            aria-current={item.active ? 'page' : undefined}
                            onClick={item.onClick}
                          >
                            {content}
                          </button>
                        );
                      })}
                    </div>
                  </div>
                ))}
            </div>

            {sidebarFooter && <div className="ab-sidebar-footer">{sidebarFooter}</div>}
          </aside>
        )}

        <main
          className={`ab-stage ${insetStage && hasSidebar ? 'is-inset' : ''} ${stageClassName ?? ''}`.trim()}
        >
          {children}
        </main>
      </div>

      <GlobalCommandPalette
        open={commandOpen}
        onOpenChange={setCommandOpen}
        currentProduct={topbarProps.currentProduct}
        items={commandItems}
        searchProvider={commandSearchProvider}
        tenantId={topbarProps.activeTenantId}
        enabledProducts={topbarProps.enabledProducts}
        urlOptions={topbarProps.urlOptions}
      />

      {agentDrawer !== false && <AgentContextDrawer {...(agentDrawer ?? {})} />}
    </div>
  );
};
