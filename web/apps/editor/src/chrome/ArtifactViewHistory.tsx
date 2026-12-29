import { useCallback, useEffect, useRef, useState } from "react";
import { api, ApiRequestError, type ArtifactViewLog } from "../api.js";
import { formatDate } from "../utils/date.js";

export function ArtifactViewHistory({ id, onBack }: { id: string; onBack: () => void }) {
  const [log, setLog] = useState<ArtifactViewLog>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [confirm, setConfirm] = useState(false);
  const sequence = useRef(0);

  const load = useCallback(
    async (before?: number, change?: () => Promise<void>) => {
      const token = ++sequence.current;
      setBusy(true);
      setError("");
      try {
        if (change) await change();
        const next = await api.listViews(id, before);
        if (token !== sequence.current) return;
        setConfirm(false);
        setLog((old) => (before && old ? { ...next, entries: [...old.entries, ...next.entries] } : next));
      } catch (reason) {
        if (token !== sequence.current) return;
        setLog(undefined);
        setConfirm(false);
        setError(
          reason instanceof ApiRequestError && reason.status === 409
            ? "浏览设置已在其他窗口更改，请刷新记录。"
            : reason instanceof Error
              ? reason.message
              : "读取浏览记录失败",
        );
      } finally {
        if (token === sequence.current) setBusy(false);
      }
    },
    [id],
  );

  useEffect(() => {
    void load();
    return () => {
      sequence.current++;
    };
  }, [load]);

  return (
    <section className="view-history" aria-label="浏览记录" aria-busy={busy}>
      <div className="revision-summary">
        <button type="button" onClick={onBack}>
          返回修订记录
        </button>
        <button type="button" disabled={busy} onClick={() => void load()}>
          刷新记录
        </button>
      </div>
      {error && <p role="alert">{error}</p>}
      {busy && !log && <p role="status">正在读取浏览记录…</p>}
      {log && (
        <>
          <div className="view-history__stats">
            <strong>浏览量 {log.total}</strong>
            <strong>浏览人数 {log.viewers}</strong>
          </div>
          <p>
            {log.enabled
              ? "已开启。打开文件时记录账号和时间，仅所有者可查看。关闭后保留已有记录。"
              : "当前未开启。开启后记录每次打开文件的账号和时间，仅所有者可查看。"}
          </p>
          <div className="history-panel__actions">
            <button
              type="button"
              className="btn btn--secondary btn--sm"
              disabled={busy || confirm}
              onClick={() => void load(undefined, () => api.setViewRecording(id, !log.enabled, log.version))}
            >
              {log.enabled ? "关闭记录" : "开启记录"}
            </button>
            {log.total > 0 && !confirm && (
              <button type="button" className="btn btn--ghost btn--sm" disabled={busy} onClick={() => setConfirm(true)}>
                清空记录
              </button>
            )}
          </div>
          {confirm && (
            <div role="group" aria-label="清空浏览记录">
              <p>将永久删除此文件的全部浏览记录，浏览量和人数归零。修订记录不受影响。</p>
              <div className="history-panel__actions">
                <button type="button" className="btn btn--ghost btn--sm" disabled={busy} onClick={() => setConfirm(false)}>
                  取消
                </button>
                <button
                  type="button"
                  className="btn btn--secondary btn--sm"
                  disabled={busy}
                  onClick={() => void load(undefined, () => api.clearViews(id))}
                >
                  确认清空
                </button>
              </div>
            </div>
          )}
          {!log.entries.length && <p className="history-panel__empty">暂无浏览记录</p>}
          <ol aria-label="浏览明细">
            {log.entries.map((entry) => (
              <li key={entry.id}>
                <bdi>{entry.viewerId}</bdi>
                <time dateTime={entry.viewedAt}>{formatDate(entry.viewedAt)}</time>
              </li>
            ))}
          </ol>
          {log.nextCursor !== null && (
            <button
              type="button"
              className="btn btn--ghost btn--sm"
              disabled={busy}
              onClick={() => void load(log.nextCursor ?? undefined)}
            >
              加载更多
            </button>
          )}
        </>
      )}
    </section>
  );
}
