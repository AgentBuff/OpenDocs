import { MAX_COLUMNS, MAX_ROWS } from "./sheetDimensions.js";
import { useEffect, useState } from "react";
import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import { cellRef } from "@open-office/spreadsheet-ui";
import { api, ApiRequestError, type PrivateColumn, type SpreadsheetPolicy, type SpreadsheetRule } from "../api.js";

export function privateColumn(policy: SpreadsheetPolicy | undefined, sheetId: string, column: number) {
  return policy?.privateColumns?.find(c => c.sheetId === sheetId && (c.wholeRow || c.column === column));
}
function lowerBound(rows: readonly number[], first: number) {
  let lo = 0, hi = rows.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rows[mid] < first) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export function hasHiddenRow(privacy: PrivateColumn, first: number, last: number) {
  const { assignedRows, hiddenRows, publicHeader } = privacy;
  if (first > last) return true;
  if (assignedRows) {
    if (publicHeader && first === 0) first++;
    if (first > last) return false;
    const i = lowerBound(assignedRows, first);
    return assignedRows[i] !== first || assignedRows[i + last - first] !== last;
  }
  return hiddenRows[lowerBound(hiddenRows, first)] <= last;
}

function inputAllowed({ inputPolicy: p }: PrivateColumn, first: number, last: number) {
  if (!p) return true;
  if (p.paused || first > last || last >= MAX_COLUMNS) return false;
  if (p.allColumns) return true;
  const i = lowerBound(p.columns, first);
  return p.columns[i] === first && p.columns[i + last - first] === last;
}

export function cellAccess(policy: SpreadsheetPolicy | undefined, sheetId: string, row: number, column: number) {
  const privacy = privateColumn(policy, sheetId, column);
  if (privacy && hasHiddenRow(privacy, row, row)) return "hidden";
  let access: "edit" | "view" = privacy && ((row === 0 && privacy.publicHeader) || !inputAllowed(privacy, column, column)) ? "view" : "edit";
  for (const rule of policy?.rules ?? []) {
    const r = rule.range;
    if (rule.sheetId !== sheetId || (r && (row < r.startRow || row > r.endRow || column < r.startColumn || column > r.endColumn))) continue;
    if (rule.defaultAccess === "hidden") return "hidden";
    if (rule.defaultAccess === "view") access = "view";
  }
  return access;
}

export function rangeVisible(policy: SpreadsheetPolicy | undefined, sheetId: string, range: GridRange) {
  return !policy?.rules.some(({ sheetId: id, defaultAccess, range: r }) =>
    id === sheetId && defaultAccess === "hidden" && (!r || (r.startRow <= range.endRow &&
      r.endRow >= range.startRow && r.startColumn <= range.endColumn && r.endColumn >= range.startColumn))) &&
    !policy?.privateColumns?.some(c => c.sheetId === sheetId &&
      (c.wholeRow || (c.column >= range.startColumn && c.column <= range.endColumn)) &&
      hasHiddenRow(c, range.startRow, range.endRow));
}

// A range command is atomic. Check intersections, including blank cells,
// without walking every coordinate of a full-row or full-column selection.
export function rangeEditable(policy: SpreadsheetPolicy | undefined, sheetId: string, range: GridRange,
  pivots?: SheetModel["metadata"]["pivots"]) {
  const overlaps = (r: GridRange) => range.startRow <= r.endRow && range.endRow >= r.startRow &&
    range.startColumn <= r.endColumn && range.endColumn >= r.startColumn;
  return !pivots?.some(p => overlaps(p.output)) &&
    !policy?.rules.some(rule => rule.sheetId === sheetId && rule.defaultAccess !== "edit" &&
      (!rule.range || overlaps(rule.range))) &&
    !policy?.privateColumns?.some(c => c.sheetId === sheetId && (c.wholeRow || (c.column >= range.startColumn &&
      c.column <= range.endColumn)) && ((c.publicHeader && range.startRow === 0) ||
      !inputAllowed(c, range.startColumn, range.endColumn) || hasHiddenRow(c, range.startRow, range.endRow)));
}
function label(range: GridRange | null) {
  if (!range) return "整张工作表";
  const a = cellRef(range.startRow, range.startColumn), b = cellRef(range.endRow, range.endColumn);
  return a === b ? a : a + ":" + b;
}
type Props = {
  id: string; sheetId: string; range: GridRange; sheets: SheetModel[]; revision: number;
  owner: boolean; onClose(): void; onShare(): void; onLocate(sheetId: string, range: GridRange): void;
};
const readable = { hidden: "不可查看", view: "可查看", edit: "可编辑" };
export function SpreadsheetProtection({ id, revision, sheetId, range, sheets, owner, onClose, onShare, onLocate }: Props) {
  const [policy, setPolicy] = useState<SpreadsheetPolicy>();
  const [people, setPeople] = useState<Awaited<ReturnType<typeof api.documentCollaborators>>>([]);
  const [busy, setBusy] = useState(false), [notice, setNotice] = useState("");
  const [draft, setDraft] = useState<SpreadsheetRule>({ sheetId, range, defaultAccess: "view", members: {} });
  const [reload, setReload] = useState(0);
  useEffect(() => {
    let active = true;
    setPolicy(undefined);
    Promise.all([api.spreadsheetProtections(id), owner ? api.documentCollaborators(id) : []]).then(([data, members]) => {
      if (!active) return;
      setPolicy(data); setPeople(members);
      setDraft(data.rules.find(r => r.sheetId === sheetId && label(r.range) === label(range)) ?? { sheetId, range, defaultAccess: "view", members: {} });
    }).catch(error => { if (active) setNotice(String(error)); });
    return () => { active = false; };
  }, [id, owner, reload, sheetId, range, revision]);
  const save = async (rules: SpreadsheetRule[]) => {
    if (!policy || busy) return;
    setBusy(true); setNotice("");
    try {
      const next = await api.spreadsheetProtections(id, { expectedVersion: policy.version, expectedRevision: revision, rules });
      setPolicy(next); setNotice("保护规则已保存");
    } catch (error) {
      if (error instanceof ApiRequestError && error.status === 409) {
        setNotice("规则或表格已变化，请核对最新内容后重试。"); setReload(v => v + 1);
      } else setNotice(String(error));
    } finally { setBusy(false); }
  };
  const choose = (target: GridRange | null) => {
    setDraft(policy?.rules.find(r => r.sheetId === sheetId && label(r.range) === label(target)) ?? { sheetId, range: target, defaultAccess: "view", members: {} });
    setNotice("");
  };
  const wholeRows = { ...range, startColumn: 0, endColumn: MAX_COLUMNS - 1 };
  const wholeColumns = { ...range, startRow: 0, endRow: MAX_ROWS - 1 };
  const name = (id: string) => sheets.find(s => s.id === id)?.name ?? "已删除工作表";
  return <aside className="document-share ss-protection" aria-label="表格保护" onKeyDown={event => {
    event.stopPropagation(); if (event.key === "Escape") onClose();
  }}>
    <header><strong>表格保护</strong><button type="button" onClick={onClose}>关闭</button></header>
    {owner && policy && <>
      <p>整行、整列保护覆盖后续新增的列或行。局部移动普通选区时，保护范围随内容分开，各块保留原权限。不能删除保护边界。重叠时采用更严格的权限。</p>
      <fieldset disabled={busy}>
        <legend>{name(draft.sheetId)} · {label(draft.range)}</legend>
        <div className="ss-protection__scope">
          <button aria-pressed={draft.sheetId === sheetId && label(range) === label(draft.range)} onClick={() => choose(range)}>当前选区 {label(range)}</button>
          <button aria-pressed={draft.sheetId === sheetId && label(wholeRows) === label(draft.range)}
            title="包括后续扩展的列" onClick={() => choose(wholeRows)}>整行保护</button>
          <button aria-pressed={draft.sheetId === sheetId && label(wholeColumns) === label(draft.range)}
            title="包括后续扩展的行" onClick={() => choose(wholeColumns)}>整列保护</button>
          <button aria-pressed={draft.sheetId === sheetId && !draft.range} onClick={() => choose(null)}>整张工作表</button>
        </div>
        <label>其他协作者<select aria-label="其他协作者" value={draft.defaultAccess} onChange={e => setDraft({ ...draft, defaultAccess: e.target.value as "hidden" | "view" })}>
          <option value="view">可查看</option><option value="hidden">不可查看</option>
        </select></label>
        {people.map(person => <label key={person.userId}><span>{person.userId}</span>
          <select aria-label={person.userId + " 的区域权限"} value={Object.hasOwn(draft.members, person.userId) ? draft.members[person.userId] : ""}
            onChange={e => {
              const members = new Map(Object.entries(draft.members));
              if (e.target.value) members.set(person.userId, e.target.value as "view" | "edit"); else members.delete(person.userId);
              setDraft({ ...draft, members: Object.fromEntries(members) });
            }}>
            <option value="">跟随默认权限</option><option value="view">可查看</option>
            {person.role === "editor" && <option value="edit">可编辑</option>}
          </select></label>)}
        {!people.length && <button onClick={onShare}>分享给协作者</button>}
        <button className="ss-protection__save" onClick={() => void save([...policy.rules.filter(r => r.sheetId !== draft.sheetId || label(r.range) !== label(draft.range)), draft])}>保存保护</button>
      </fieldset>
    </>}
    {notice && <p role="status">{notice}</p>}
    {policy && <><strong>已保护范围（{policy.rules.length}）</strong>
      <ul>{policy.rules.map((rule, i) => <li key={i}>
        <span>{owner && rule.range ? <button type="button" className="ss-protection__locate"
          aria-label={"定位 " + name(rule.sheetId) + " " + label(rule.range)}
          title="在工作表中定位保护范围" disabled={busy}
          onClick={() => rule.range && onLocate(rule.sheetId, rule.range)}>
          {name(rule.sheetId)} · {label(rule.range)}
        </button> : name(rule.sheetId) + " · " + label(rule.range)}
          <br/>{owner ? "默认" : "你"}{readable[rule.defaultAccess]}</span>
        {owner && <><button disabled={busy} onClick={() => { setDraft(rule); setNotice(""); }}>修改</button>
          <button disabled={busy} onClick={() => void save(policy.rules.filter(r => r !== rule))}>解除保护</button></>}
      </li>)}</ul></>}
  </aside>;
}
