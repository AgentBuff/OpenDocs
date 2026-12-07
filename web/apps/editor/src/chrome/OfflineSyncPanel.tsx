import "../styles/offline-sync.css";
import type { OfflineArtifactSession } from "../runtime/offlineArtifactSession.js";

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

export function OfflineSyncPanel({ session }: { session: OfflineArtifactSession }) {
  const state = session.readState();
  const conflicts = state.conflicts?.length ?? 0;
  if (!state.pendingCount && !state.error && !state.recoveryWarning && !state.offline) return null;
  // A canonical validation rejection never entered the outbox. Show the editing
  // error once, without implying that retrying network synchronization can fix it.
  if (state.error && state.snapshot && !state.pendingCount && !state.offline && !conflicts && !state.recoveryWarning) {
    return <aside aria-label="编辑错误" className="offline-sync-panel" role="alert"><span>{state.error}</span></aside>;
  }
  return <aside aria-label="离线同步" className="offline-sync-panel" role={conflicts || state.error ? "alert" : "status"}>
    <span>{conflicts ? "发现同时编辑，你的修改已保存在本机，请选择要保留的内容。" : state.offline ? `当前离线，${state.pendingCount ? `${state.pendingCount} 项更改已保存在本机` : "正在显示本机副本"}。联网后会继续同步。` : state.pendingCount ? `${state.pendingCount} 项更改等待同步。` : "同步状态"}</span>
    {state.error && <span>{state.error}</span>}
    {state.recoveryWarning && <span>{state.recoveryWarning}</span>}
    {conflicts ? <>
      <details className="offline-sync-panel__versions"><summary>比较本机和远端内容</summary>
        {state.conflicts?.map((conflict, index) => <div key={conflict.target} className="offline-sync-panel__comparison">
          <strong>冲突内容 {index + 1}</strong>
          <div><b>我的修改</b><pre>{conflictPreview(conflict.local)}</pre></div>
          <div><b>远端修改</b><pre>{conflictPreview(conflict.remote)}</pre></div>
        </div>)}
      </details>
      <button disabled={state.saving} onClick={() => { void session.resolveConflict("local"); }}>保留我的修改</button>
      <button disabled={state.saving} onClick={() => { void session.resolveConflict("remote"); }}>采用远端修改</button>
    </> : <button disabled={state.saving} onClick={() => { void session.refresh(); }}>重试同步</button>}
  </aside>;
}
