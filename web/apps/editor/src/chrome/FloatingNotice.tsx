import type { ReactNode } from "react";

export type NoticeTone = "info" | "success" | "warning" | "danger";

function ToneIcon({ tone }: { tone: NoticeTone }) {
  if (tone === "success") {
    return (
      <span className="oo-notify__icon oo-notify__icon--success" aria-hidden="true">
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
          <circle cx="8" cy="8" r="6.5" stroke="currentColor" strokeWidth="1.5" />
          <path d="M5.2 8.1 7.1 10l3.7-3.8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      </span>
    );
  }
  if (tone === "warning") {
    return (
      <span className="oo-notify__icon oo-notify__icon--warning" aria-hidden="true">
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
          <path d="M8 2.2 14.2 13H1.8L8 2.2Z" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
          <path d="M8 6.2v3.3" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <circle cx="8" cy="11.3" r="0.75" fill="currentColor" />
        </svg>
      </span>
    );
  }
  if (tone === "danger") {
    return (
      <span className="oo-notify__icon oo-notify__icon--danger" aria-hidden="true">
        <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
          <circle cx="8" cy="8" r="6.5" stroke="currentColor" strokeWidth="1.5" />
          <path d="M8 4.8v3.8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <circle cx="8" cy="11.1" r="0.8" fill="currentColor" />
        </svg>
      </span>
    );
  }
  return (
    <span className="oo-notify__icon oo-notify__icon--info" aria-hidden="true">
      <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
        <circle cx="8" cy="8" r="6.5" stroke="currentColor" strokeWidth="1.5" />
        <path d="M8 7.2v3.8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
        <circle cx="8" cy="4.9" r="0.8" fill="currentColor" />
      </svg>
    </span>
  );
}

/**
 * Centered floating toast/notification stack.
 * Fixed overlay outside layout flow so messages never push editor toolbars or canvases.
 */
export function FloatingNoticeStack({ children, aboveStatusBar }: { children: ReactNode; aboveStatusBar?: boolean }) {
  return (
    <div className="oo-notify-stack" data-oo-notice-stack="true" data-above-status-bar={aboveStatusBar || undefined}>
      {children}
    </div>
  );
}

/** Compact floating toast pill for transient status, info, success, warning, or error messages. */
export function FloatingToast({
  tone = "info",
  role,
  ariaLabel,
  onClose,
  actions,
  children,
}: {
  tone?: NoticeTone;
  role?: "status" | "alert";
  ariaLabel?: string;
  onClose?: () => void;
  actions?: ReactNode;
  children: ReactNode;
}) {
  const effectiveRole = role ?? (tone === "danger" ? "alert" : "status");
  return (
    <div
      className={`oo-notify-toast oo-notify-toast--${tone}`}
      role={effectiveRole}
      aria-live={effectiveRole === "alert" ? "assertive" : "polite"}
      aria-label={ariaLabel}
    >
      <ToneIcon tone={tone} />
      <span className="oo-notify-toast__text">{children}</span>
      {actions && <span className="oo-notify-toast__actions">{actions}</span>}
      {onClose && (
        <button
          type="button"
          className="oo-notify__close"
          aria-label="关闭提示"
          onClick={onClose}
        >
          ×
        </button>
      )}
    </div>
  );
}

/** Rich floating notification card for structured reports, import differences, and conflict resolution. */
export function FloatingNoticeCard({
  as = "aside",
  tone = "warning",
  role,
  ariaLabel,
  title,
  onClose,
  actions,
  children,
}: {
  as?: "aside" | "section";
  tone?: NoticeTone;
  role?: "status" | "alert" | "region";
  ariaLabel?: string;
  title: ReactNode;
  onClose?: () => void;
  actions?: ReactNode;
  children?: ReactNode;
}) {
  const Tag = as;
  return (
    <Tag
      className={`oo-notify-card oo-notify-card--${tone}`}
      role={role}
      aria-label={ariaLabel}
    >
      <div className="oo-notify-card__head">
        <div className="oo-notify-card__title-group">
          <ToneIcon tone={tone} />
          <strong className="oo-notify-card__title">{title}</strong>
        </div>
        {onClose && (
          <button
            type="button"
            className="oo-notify__close"
            aria-label="关闭提示"
            onClick={onClose}
          >
            ×
          </button>
        )}
      </div>
      {children && <div className="oo-notify-card__body">{children}</div>}
      {actions && <div className="oo-notify-card__actions">{actions}</div>}
    </Tag>
  );
}
