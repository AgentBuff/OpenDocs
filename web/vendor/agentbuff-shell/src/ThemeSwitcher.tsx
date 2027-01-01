import React, { useEffect, useRef, useState } from 'react';
import { Check, Moon, Sun, SunMedium } from 'lucide-react';
import { THEME_OPTIONS, type ThemeMode } from '@agentbuff/tokens';
import { useAgentBuffTheme } from './useTheme.js';

export interface ThemeSwitcherProps {
  /** Display mode: `'popover'` (default icon trigger), `'segmented'` (3 pills), or `'cycle'` (single click cycles). */
  variant?: 'popover' | 'segmented' | 'cycle';
  /** Controlled theme override (optional; defaults to synced `@agentbuff/tokens` runtime). */
  value?: ThemeMode;
  /** Controlled change handler (optional). */
  onChange?: (theme: ThemeMode) => void;
  className?: string;
}

const ThemeIcon: React.FC<{ mode: ThemeMode; size?: number }> = ({ mode, size = 15 }) => {
  if (mode === 'dark') return <Moon size={size} />;
  if (mode === 'soft') return <SunMedium size={size} />;
  return <Sun size={size} />;
};

export const ThemeSwitcher: React.FC<ThemeSwitcherProps> = ({
  variant = 'popover',
  value,
  onChange,
  className,
}) => {
  const { theme: syncedTheme, setTheme: setSyncedTheme } = useAgentBuffTheme();
  const active = value ?? syncedTheme;
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);

  const selectTheme = (next: ThemeMode) => {
    setSyncedTheme(next);
    onChange?.(next);
    setOpen(false);
  };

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

  if (variant === 'segmented') {
    return (
      <div
        className={`ab-theme-segmented ${className ?? ''}`.trim()}
        role="radiogroup"
        aria-label="切换主题"
      >
        {THEME_OPTIONS.map((opt) => {
          const isCurrent = opt.id === active;
          return (
            <button
              key={opt.id}
              type="button"
              role="radio"
              aria-checked={isCurrent}
              className={`ab-theme-seg-btn ${isCurrent ? 'is-active' : ''}`}
              onClick={() => selectTheme(opt.id)}
              title={`${opt.label} (${opt.labelEn})`}
            >
              <ThemeIcon mode={opt.id} size={13} />
              <span>{opt.label}</span>
            </button>
          );
        })}
      </div>
    );
  }

  if (variant === 'cycle') {
    const activeMeta = THEME_OPTIONS.find((t) => t.id === active) ?? THEME_OPTIONS[0];
    const nextMode: ThemeMode = active === 'light' ? 'dark' : active === 'dark' ? 'soft' : 'light';
    return (
      <button
        type="button"
        className={`ab-icon-btn ${className ?? ''}`.trim()}
        aria-label={`当前主题：${activeMeta.label}，点击切换`}
        title={`主题：${activeMeta.label}`}
        onClick={() => selectTheme(nextMode)}
      >
        <ThemeIcon mode={active} size={16} />
      </button>
    );
  }

  const activeMeta = THEME_OPTIONS.find((t) => t.id === active) ?? THEME_OPTIONS[0];

  return (
    <div ref={rootRef} className={`ab-switcher ${className ?? ''}`.trim()}>
      <button
        type="button"
        className="ab-icon-btn"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={`切换主题，当前：${activeMeta.label}`}
        title={`外观主题：${activeMeta.label}`}
        onClick={() => setOpen((v) => !v)}
      >
        <ThemeIcon mode={active} size={16} />
      </button>

      {open && (
        <div
          className="ab-popover ab-popover--right ab-theme-menu"
          role="menu"
          aria-label="选择主题"
        >
          <div className="ab-menu-header">
            <span className="ab-menu-title">外观主题</span>
            <span className="ab-menu-badge">全套件同步</span>
          </div>
          <div className="ab-menu-list">
            {THEME_OPTIONS.map((opt) => {
              const isCurrent = opt.id === active;
              return (
                <button
                  key={opt.id}
                  type="button"
                  role="menuitemradio"
                  aria-checked={isCurrent}
                  className={`ab-menu-item ab-theme-item ${isCurrent ? 'is-active' : ''}`}
                  onClick={() => selectTheme(opt.id)}
                >
                  <span
                    className="ab-theme-swatch"
                    style={{
                      background: opt.swatchBg,
                      borderColor: opt.id === 'dark' ? 'rgba(255,255,255,0.2)' : 'rgba(0,0,0,0.12)',
                    }}
                  >
                    <span
                      className="ab-theme-swatch-dot"
                      style={{ background: opt.swatchInk }}
                    />
                  </span>
                  <span className="ab-theme-item-body">
                    <span className="ab-theme-item-label">{opt.label}</span>
                    <span className="ab-theme-item-desc">{opt.description}</span>
                  </span>
                  {isCurrent && <Check size={14} className="ab-check-icon" />}
                </button>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
};
