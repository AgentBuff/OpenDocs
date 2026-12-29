import { useEffect, useRef, useState, type KeyboardEvent } from "react";
import { useThemeRuntime, type ThemeName } from "../foundation/theme.js";
import { Popover } from "../overlay/components.js";
import type { OverlayPlacement } from "../overlay/types.js";
import { cx } from "../shared/cx.js";

export interface ThemeSwitcherProps {
  className?: string;
  align?: "start" | "center" | "end";
  placement?: "top" | "bottom";
  compact?: boolean;
}

function resolvePlacement(
  placement: "top" | "bottom",
  align: "start" | "center" | "end",
): OverlayPlacement {
  if (align === "center") return placement;
  return `${placement}-${align}`;
}

function ThemeGlyph({ theme }: { theme: ThemeName }) {
  if (theme === "office-dark") {
    return (
      <svg
        className="oo-theme-switcher__icon"
        data-theme-icon="moon"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
        focusable="false"
      >
        <path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79Z" />
      </svg>
    );
  }
  if (theme === "office-soft") {
    return (
      <svg
        className="oo-theme-switcher__icon"
        data-theme-icon="cloud"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
        focusable="false"
      >
        <path d="M17.5 19H9a7 7 0 1 1 6.71-9h1.79a4.5 4.5 0 1 1 0 9Z" />
      </svg>
    );
  }
  return (
    <svg
      className="oo-theme-switcher__icon"
      data-theme-icon="sun"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
    >
      <circle cx="12" cy="12" r="4" />
      <path d="M12 2v2" />
      <path d="M12 20v2" />
      <path d="m4.93 4.93 1.41 1.41" />
      <path d="m17.66 17.66 1.41 1.41" />
      <path d="M2 12h2" />
      <path d="M20 12h2" />
      <path d="m6.34 17.66-1.41 1.41" />
      <path d="m19.07 4.93-1.41 1.41" />
    </svg>
  );
}

function CheckGlyph() {
  return (
    <svg
      className="oo-theme-switcher__check-icon"
      viewBox="0 0 24 24"
      width="14"
      height="14"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.1"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
    >
      <path d="M20 6 9 17l-5-5" />
    </svg>
  );
}

/**
 * Shared color palette switcher powered by ThemeRuntime + Popover.
 */
export function ThemeSwitcher({
  className,
  align = "end",
  placement = "bottom",
  compact = false,
}: ThemeSwitcherProps) {
  const { theme, setTheme, themes, themeLabel } = useThemeRuntime();
  const [open, setOpen] = useState(false);

  const selectedRef = useRef<HTMLButtonElement>(null);
  // The portal starts hidden until the popover measures its position.
  useEffect(() => {
    if (!open) return;
    const frame = requestAnimationFrame(() => selectedRef.current?.focus({ preventScroll: true }));
    return () => cancelAnimationFrame(frame);
  }, [open]);

  const label = `选择配色（当前为${themeLabel}）`;
  const popoverPlacement = resolvePlacement(placement, align);

  const handleSelect = (next: ThemeName) => {
    setTheme(next);
    setOpen(false);
  };

  const handleMenuKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key === "Tab") {
      setOpen(false);
      return;
    }
    const items = Array.from(
      event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="menuitemradio"]:not(:disabled)'),
    );
    if (items.length === 0) return;
    const currentIndex = items.indexOf(document.activeElement as HTMLButtonElement);
    if (event.key === "ArrowDown") {
      event.preventDefault();
      items[(currentIndex + 1 + items.length) % items.length]?.focus();
    } else if (event.key === "ArrowUp") {
      event.preventDefault();
      items[(currentIndex - 1 + items.length) % items.length]?.focus();
    } else if (event.key === "Home") {
      event.preventDefault();
      items[0]?.focus();
    } else if (event.key === "End") {
      event.preventDefault();
      items[items.length - 1]?.focus();
    }
  };

  const menu = (
    <div
      className="oo-theme-switcher__menu"
      role="menu"
      aria-label="选择配色"
      onKeyDown={handleMenuKeyDown}
    >
      {themes.map((opt) => {
        const isActive = opt.id === theme;
        return (
          <button
            key={opt.id}
            type="button"
            role="menuitemradio"
            aria-label={opt.label}
            aria-checked={isActive}
            ref={isActive ? selectedRef : undefined}
            tabIndex={isActive ? 0 : -1}
            data-theme-option={opt.id}
            title={opt.description}
            className={cx("oo-theme-switcher__item", isActive && "is-active")}
            onClick={() => handleSelect(opt.id)}
          >
            <span
              className="oo-theme-switcher__swatch"
              aria-hidden="true"
              style={{
                background: opt.swatch,
                border: `1px solid ${opt.swatchBorder}`,
              }}
            />
            <span className="oo-theme-switcher__label">{opt.label}</span>
            {isActive ? (
              <span className="oo-theme-switcher__check" aria-hidden="true">
                <CheckGlyph />
              </span>
            ) : null}
          </button>
        );
      })}
    </div>
  );

  return (
    <Popover
      open={open}
      onOpenChange={setOpen}
      placement={popoverPlacement}
      offset={6}
      role="presentation"
      className={cx("oo-theme-switcher", compact && "oo-theme-switcher--compact", className)}
      popupClassName="oo-overlay--menu"
      content={menu}
    >
      <button
        type="button"
        className={cx("oo-theme-switcher__trigger", compact && "oo-theme-switcher__trigger--compact")}
        title={label}
        aria-label={label}
        aria-haspopup="menu"
      >
        <ThemeGlyph theme={theme} />
      </button>
    </Popover>
  );
}
