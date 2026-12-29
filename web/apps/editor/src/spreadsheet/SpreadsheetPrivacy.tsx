import { useEffect, useRef, useState } from "react";
import { columnToLetters } from "@open-office/spreadsheet-ui";
import { api, ApiRequestError, type SpreadsheetPolicy } from "../api.js";
import { privateColumn } from "./SpreadsheetProtection.js";

export function useOwnerProtection(id: string, owner: boolean) {
  const [current, set] = useState<SpreadsheetPolicy>();
  useEffect(() => {
    if (!owner) return;
    let active = true;
    const refresh = async () => {
      try {
        const data = await api.spreadsheetProtections(id);
        if (active) set(previous => previous && (previous.version > data.version || (previous.version === data.version && previous.collectionSheetId === data.collectionSheetId)) ? previous : data);
      } catch { /* Keep the last known restrictions. Opening a dialog checks the latest policy. */ }
    };
    void refresh();
    window.addEventListener("focus", refresh);
    const timer = window.setInterval(refresh, 10000);
    return () => { active = false; window.removeEventListener("focus", refresh); clearInterval(timer); };
  }, [id, owner]);
  return [current, set] as const;
}

export interface PrivacyTarget { sheetId: string; name: string; column: number; expectedRevision: number }
export function SpreadsheetPrivacy({ id, target, close, saved }: {
  id: string; target: PrivacyTarget; close(): void; saved(data: SpreadsheetPolicy, message: string): void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [policy, set] = useState<SpreadsheetPolicy>();
  const [busy, pending] = useState(false);
  const [error, showError] = useState("");
  const { sheetId, column, name, expectedRevision } = target;
  const label = columnToLetters(column) + " 列";
  const enabled = !!privateColumn(policy, sheetId, column);
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    let active = true;
    api.spreadsheetProtections(id).then(data => { if (active) set(data); })
      .catch(() => { if (active) showError("无法读取隐私设置，请联网后重试。"); });
    return () => { active = false; dialog.close(); };
  }, [id]);
  async function save() {
    if (!policy || busy) return;
    pending(true);
    try {
      const next = await api.spreadsheetProtections(id, { sheetId, column, expectedRevision, expectedVersion: policy.version, enabled: !enabled });
      saved(next, label + (enabled ? "已关闭隐私填写" : "已开启隐私填写"));
    } catch (reason) {
      showError(reason instanceof ApiRequestError && reason.status === 409
        ? "工作簿或权限已更新，请关闭后重新打开确认。" : reason instanceof Error ? reason.message : "保存失败，请重试。");
      pending(false);
    }
  }
  return <dialog ref={ref} className="ss-privacy" aria-label="隐私填写" onKeyDown={e => e.stopPropagation()}
    onCancel={e => { e.preventDefault(); if (!busy) close(); }}>
    <form onSubmit={event => { event.preventDefault(); void save(); }}>
      <h2>隐私填写</h2>
      <strong>{name} · {label}</strong>
      {policy && (enabled ? <>
        <p>关闭后，其他成员将能按现有表格权限查看本列内容。请先确认其中没有需要保密的信息。</p>
        <p>再次开启时，已有内容将仅对文件所有者可见。</p>
      </> : <>
        <p>开启后，每个单元格的内容仅填写者和文件所有者可见。其他编辑者可以填写空白单元格。</p>
        <p>本列已有内容仅所有者可见。开启期间不支持排序、增删行列、撤销、恢复版本或转交所有权。</p>
      </>)}
      {error && <p role="alert">{error}</p>}
      <footer><button type="button" disabled={busy} onClick={close}>取消</button>
        {policy && <button type="submit" disabled={busy || !!error}>{enabled ? "确认关闭" : "开启隐私填写"}</button>}</footer>
    </form>
  </dialog>;
}
