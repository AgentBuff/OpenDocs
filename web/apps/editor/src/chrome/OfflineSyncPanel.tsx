import { useEffect, useState } from "react";
import "../styles/offline-sync.css";
import { downloadLocalSnapshot } from "../runtime/localDraft.js";
import { ConflictReview } from "./ConflictReview.js";
import type { OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";

/** Delay before showing a pending-sync notice while online so normal fast auto-saves never flash. */
const ONLINE_PENDING_DELAY_MS = 2500;

/** A readable preview; complete canonical copies remain preserved in the recovery record. */
function conflictPreview(value: unknown): string {
  if (value == null) return "该内容已删除或尚不存在";
  if (typeof value !== "object") return String(value);
  const output: string[] = [];
  const labels: Record<string, string> = { text: "文字", name: "名称", value: "内容", x: "横向位置", y: "纵向位置", width: "宽度", height: "高度", rotation: "旋转", fontSize: "字号", fontFamily: "字体", fill: "填充", color: "颜色", fillColor: "填充颜色", borderColor: "边框颜色", textColor: "文字颜色", collapsed: "折叠", shape: "形状" };
  const visit = (item: unknown) => {
    if (!item || typeof item !== "object") return;
    for (const [key, field] of Object.entries(item)) {
      if (labels[key] && (typeof field === "string" || typeof field === "number" || typeof field === "boolean")) output.push(`${labels[key]}：${String(field)}`);
      else if (field && typeof field === "object") visit(field);
    }
  };
  visit(value);
  return output.length ? [...new Set(output)].join("\n") : "已保留此版本的对象与格式";
}

export function OfflineSyncPanel({
  session,
  embedded = false,
  allowDraft = false,
  preview,
  targetLabel,
}: {
  session: OfflineArtifactSession;
  allowDraft?: boolean;
  targetLabel?: (target: string) => string | undefined;
  preview?: (target: string, value: unknown) => string | undefined;
  /** Render as a direct item inside a parent `FloatingNoticeStack` to prevent overlapping fixed stacks. */
  embedded?: boolean;
}) {
  const state = session.readState();
  const conflicts = state.conflicts?.length ?? 0;
  const hasImmediateSignal = Boolean(conflicts || state.error || state.recoveryWarning || state.offline);
  const isOnlinePendingOnly = !hasImmediateSignal && state.pendingCount > 0;
  const canCollapse = !state.memoryOnly && state.offline && !conflicts && !state.recoveryWarning && !state.error;
  const [retryOffline, setRetryOffline] = useState(false);
  const [collapsed, setCollapsed] = useState(false);
  useEffect(() => { setCollapsed(false); setRetryOffline(false); }, [canCollapse, session]);
  const [stalledPending, setStalledPending] = useState(false);

  useEffect(() => {
    if (!isOnlinePendingOnly) {
      setStalledPending(false);
      return;
    }
    const timer = window.setTimeout(() => setStalledPending(true), ONLINE_PENDING_DELAY_MS);
    return () => window.clearTimeout(timer);
  }, [isOnlinePendingOnly]);

  if (!hasImmediateSignal && !stalledPending) return null;

  let content: JSX.Element;

  // A canonical validation rejection never entered the outbox. Show the editing
  // error once, without implying that retrying network synchronization can fix it.
  if (state.error && state.snapshot && !state.pendingCount && !state.offline && !conflicts && !state.recoveryWarning) {
    content = (
      <aside aria-label="编辑错误" className="offline-sync-panel offline-sync-panel--danger oo-notify-toast oo-notify-toast--danger" role="alert">
        <span className="oo-notify__icon oo-notify__icon--danger" aria-hidden="true">
          <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
            <circle cx="8" cy="8" r="6.5" stroke="currentColor" strokeWidth="1.5" />
            <path d="M8 4.8v3.8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
            <circle cx="8" cy="11.1" r="0.8" fill="currentColor" />
          </svg>
        </span>
        <span className="oo-notify-toast__text">{state.error}</span>
      </aside>
    );
  } else if (canCollapse && collapsed) {
    content = (
      <aside aria-label="离线同步" className="offline-sync-panel offline-sync-panel--compact" role="status">
        <button type="button" aria-label="展开同步提示" aria-expanded="false" onClick={() => setCollapsed(false)}>
          离线{state.pendingCount ? ` · ${state.pendingCount} 项待同步` : ""} ▾
        </button>
      </aside>
    );
  } else {
    const tone = conflicts || state.error ? "danger" : "warning";
    const draft = allowDraft && !state.memoryOnly && state.pendingCount && state.snapshot && state.committedSnapshot
      && state.snapshot.artifact.revision > state.committedSnapshot.artifact.revision ? state.snapshot : null;
    const summaryText = conflicts
      ? state.independentConflicts
        ? `发现同时编辑，${conflicts} 处冲突。可逐项选择，也可统一保留一个版本。`
        : "发现同时编辑。采用远端修改将放弃整项冲突操作，其他操作会继续同步。"
      : state.memoryOnly && (state.offline || state.pendingCount)
        ? `${state.offline ? "当前离线，" : ""}${state.pendingCount ? state.pendingCount + " 项更改仅保留在此页面" : "此表格不保存离线副本"}。请在关闭页面或登录到期前联网完成同步。`
      : state.offline
        ? `当前离线，${state.pendingCount ? `${state.pendingCount} 项更改${state.recoveryWarning ? "等待同步" : "已保存在本机"}` : "正在显示本机副本"}。联网后会继续同步。`
        : state.pendingCount
          ? `${state.pendingCount} 项更改等待同步。`
          : "同步状态";

    content = (
      <aside
        aria-label="离线同步"
        className={`offline-sync-panel oo-notify-card oo-notify-card--${tone}`}
        role={conflicts || state.error ? "alert" : "status"}
      >
        <div className="offline-sync-panel__row">
          <span className={`oo-notify__icon oo-notify__icon--${tone}`} aria-hidden="true">
            <svg viewBox="0 0 16 16" width="14" height="14" fill="none">
              <path d="M8 2.2 14.2 13H1.8L8 2.2Z" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
              <path d="M8 6.2v3.3" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
              <circle cx="8" cy="11.3" r="0.75" fill="currentColor" />
            </svg>
          </span>
          <div className="offline-sync-panel__copy">
            <span className="offline-sync-panel__summary">{summaryText}</span>
            {retryOffline && canCollapse && <span className="offline-sync-panel__detail">仍未联网，请检查网络连接。</span>}
            {state.error && <span className="offline-sync-panel__detail">{state.error}</span>}
            {state.recoveryWarning && <span className="offline-sync-panel__detail">{state.recoveryWarning}</span>}
          </div>
        </div>
        {(!conflicts || draft) && (
          <div className="offline-sync-panel__actions">
            {!conflicts && <button type="button" disabled={state.saving} onClick={async () => { await session.refresh(); setRetryOffline(session.readState().offline); }}>重试同步</button>}
            {draft && <button type="button" aria-label="下载本地草稿" title="下载已完成编辑的 JSON 快照，不含输入中的文字和外部资源" onClick={() => downloadLocalSnapshot(draft)}>下载本地草稿</button>}
            {canCollapse && <button type="button" aria-expanded="true" onClick={() => setCollapsed(true)}>收起同步提示</button>}
          </div>
        )}
        {state.conflicts?.length ? (
          <ConflictReview
            items={state.conflicts}
            saving={state.saving}
            independent={state.independentConflicts}
            onResolve={choice => session.resolveConflict(choice)}
            describe={({ target, local, remote }, index) => ({
              target,
              label: targetLabel?.(target) ?? `冲突内容 ${index + 1}`,
              local: preview?.(target, local) ?? conflictPreview(local),
              remote: preview?.(target, remote) ?? conflictPreview(remote),
            })}
          />
        ) : null}
      </aside>
    );
  }

  if (embedded) return content;
  return <div className="oo-notify-stack">{content}</div>;
}
