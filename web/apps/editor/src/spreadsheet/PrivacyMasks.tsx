import { useState } from "react";
import { columnToLetters, lettersToColumn } from "@open-office/spreadsheet-ui";
import { api, ApiRequestError, type PrivacyMask, type PrivateColumn, type SpreadsheetPolicy } from "../api.js";
import type { PrivacyTarget } from "./SpreadsheetPrivacy.js";

type Entry = { letters: string; kind: PrivacyMask["kind"] };

export function PrivacyMasks({ id, target, managed, version, current, back, saved, busy, pending }: {
  id: string; target: PrivacyTarget; managed: boolean; version: number; current: PrivateColumn;
  back(): void; saved(data: SpreadsheetPolicy, message: string): void;
  busy: boolean; pending(value: boolean): void;
}) {
  const { sheetId, name, column, columns, expectedRevision } = target;
  const [entries, set] = useState<Entry[]>(() => current.maskRules?.map(r => ({
    letters: columnToLetters(r.column), kind: r.kind,
  })) ?? [{ letters: columnToLetters(managed ? Math.max(2,column) : column), kind: "mobile" }]);
  const [confirmed, approve] = useState(false);
  const [error, showError] = useState("");
  const update = (next: Entry[]) => { set(next); approve(false); showError(""); };
  const rules = entries.map(({letters, kind}) => ({
    column: /^[a-z]{1,3}$/i.test(letters) ? lettersToColumn(letters) : -1, kind,
  }));
  const invalid = managed && rules.some(r => r.column < 2)
    ? "请选择 C 列及以后的问题列，提交时间和填写账号不可设置尾号"
    : rules.some(r => r.column < 0 || r.column >= columns || (!current.wholeRow && r.column !== current.column))
    ? `请输入 A 至 ${columnToLetters(columns-1)} 之间的有效列号`
    : new Set(rules.map(r => r.column)).size !== rules.length ? "同一列只能选择一种脱敏方式" : "";
  const canSave = !busy && !invalid && (rules.length ? confirmed : !!current.maskRules?.length);
  async function save() {
    if (!canSave) return;
    pending(true);
    try {
      const policy = await api.spreadsheetProtections(id, { sheetId, column, expectedRevision, expectedVersion: version,
        enabled: true, wholeRow: current.wholeRow, maskRules: rules });
      saved(policy, rules.length ? "已保存脱敏显示设置" : "已恢复完全隐藏");
    } catch (reason) {
      showError(reason instanceof ApiRequestError && reason.status === 400 ? reason.message
        : reason instanceof ApiRequestError && reason.status === 409
        ? "工作簿或权限已更新，请关闭后重新打开确认。" : "无法保存脱敏设置，请检查权限和网络。");
      pending(false);
    }
  }
  return <form className="ss-privacy__masks" onSubmit={e => { e.preventDefault(); void save(); }}>
    <h2>脱敏显示</h2>
    <strong>{name} · {current.wholeRow ? "整行隐私" : columnToLetters(column) + " 列"}</strong>
    <p>已直接获邀、在此隐私范围内有分配行或填写记录的编辑者，可看到他人记录的末四位。只读成员、未分配行和额外禁止查看的区域仍完全隐藏。</p>
    {managed && <p>请选择 C 列起的已有问题列。提交时间和填写账号始终隐藏。</p>}
    <fieldset disabled={busy}>
      <legend>向其他填写者显示的列</legend>
      {entries.map(({letters, kind}, i) => <div className="ss-privacy__rule" key={i}>
        <input aria-label={`第 ${i+1} 条脱敏列号`} value={letters} placeholder="列号" maxLength={3} disabled={!current.wholeRow}
          onChange={e => update(entries.map((r,j) => i === j ? { ...r, letters: e.target.value.toUpperCase() } : r))} />
        <select aria-label={`第 ${i+1} 条脱敏类型`} value={kind}
          onChange={e => update(entries.map((r,j) => i === j ? { ...r, kind: e.target.value as Entry["kind"] } : r))}>
          <option value="mobile">手机号末四位</option>
          <option value="identity">身份证号末四位</option>
        </select>
        <button type="button" aria-label={`移除第 ${i+1} 条脱敏规则`} onClick={() => update(entries.filter((_,j) => i !== j))}>移除</button>
      </div>)}
      {entries.length < (current.wholeRow ? 16 : 1) && <button type="button"
        onClick={() => update([...entries, {letters: current.wholeRow ? "" : columnToLetters(column), kind: "mobile"}])}>添加脱敏列</button>}
    </fieldset>
    {entries.length > 0 ? <>
      <p>显示示例　<span className="ss-grid__mask">•••• 0123</span>　仅识别 11 位大陆手机号和文本格式的 18 位身份证号。其他内容完全隐藏。</p>
      <label><input type="checkbox" disabled={busy} checked={confirmed} onChange={e => approve(e.target.checked)} />
        我已核对列号，允许其他填写者查看这些列已有和新增记录的末四位</label>
    </> : <p>不显示任何尾号，原有填写权限保持不变。</p>}
    {(invalid || error) && <p role="alert">{invalid || error}</p>}
    <footer>
      <button type="button" disabled={busy} onClick={back}>返回</button>
      <button type="submit" disabled={!canSave}>{entries.length ? "保存脱敏设置" : "恢复完全隐藏"}</button>
    </footer>
  </form>;
}
