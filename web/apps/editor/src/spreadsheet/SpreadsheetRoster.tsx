import { useEffect, useMemo, useState } from "react";
import type { SheetModel } from "@open-office/schema/artifact";
import { api, type RowAssignment, type RowInputPolicy } from "../api.js";
import { AccountImporter, RosterProgress } from "./RosterPanels.js";
import { rosterChanges } from "./rosterTools.js";

export function parseRoster(text: string, editors: readonly string[], header: boolean, rows: number) {
  const assignments: RowAssignment[] = [];
  const used = new Set<number>();
  const members = new Set(editors);
  for (const [i, raw] of text.split(/\r?\n/).entries()) {
    if (!raw.trim()) continue;
    const match = /^(\d+)[\t ,，]+(.+)$/.exec(raw.trim());
    if (!match) return { error: "名单第 " + (i + 1) + " 行需要填写行号和编辑者账号。" };
    const row = Number(match[1]) - 1, userId = match[2].trim();
    if (row < (header ? 1 : 0) || row >= rows) return { error: "请使用第 " + (header ? 2 : 1) + " 至 " + rows + " 行。" };
    if (used.has(row)) return { error: "第 " + (row + 1) + " 行重复分配，请只保留一个账号。" };
    if (!members.has(userId)) return { error: "第 " + (row + 1) + " 行的账号不在本文件的编辑者名单中。" };
    used.add(row);
    assignments.push({ row, userId });
  }
  return { assignments };
}

function format(entries: RowAssignment[]) {
  return entries.map(a => (a.row + 1) + "\t" + a.userId).join("\n");
}

const empty: RowAssignment[] = [];

export function SpreadsheetRoster({ id, header, rows, row, initial = empty, busy, onChange, sheet, width, inputs, locate }: {
  sheet: SheetModel; width: number; inputs?: RowInputPolicy; locate(row: number, column: number): void;
  id: string; header: boolean; rows: number; row: number; initial?: RowAssignment[]; busy: boolean;
  onChange(value: RowAssignment[] | undefined): void;
}) {
  const [editors, setEditors] = useState<string[]>();
  const [failed, setFailed] = useState(false);
  const original = useMemo(() => format(initial), [initial]);
  const [text, setText] = useState(original);
  const [panel, setPanel] = useState<"import" | "progress">();
  const [line, setLine] = useState(String(Math.max(row + 1, header ? 2 : 1)));
  const [account, setAccount] = useState("");
  const [approved, approve] = useState<{ text: string; header: boolean }>();
  const confirmed = !panel && approved?.text === text && approved.header === header;
  useEffect(() => {
    approve(undefined);
    setPanel(undefined);
    if (header) setLine(current => current === "1" ? "2" : current);
  }, [header]);
  useEffect(() => {
    let active = true;
    api.documentCollaborators(id).then(data => {
      if (active) setEditors(data.filter(person => person.role === "editor").map(person => person.userId));
    }).catch(() => { if (active) setFailed(true); });
    return () => { active = false; };
  }, [id]);
  const result = useMemo(() => editors ? parseRoster(text, editors, header, rows) : undefined, [editors, text, header, rows]);
  useEffect(() => {
    onChange(confirmed ? result?.assignments : undefined);
    return () => onChange(undefined);
  }, [confirmed, result, onChange]);
  const update = (value: string) => { setText(value); approve(undefined); onChange(undefined); };
  const changes = useMemo(() => result?.assignments && rosterChanges(initial, result.assignments), [initial, result]);
  const open = (view: "import" | "progress") => { setPanel(view); approve(undefined); onChange(undefined); };
  if (!editors) return <p role="status">{failed ? "无法获取编辑者，请关闭后重试。" : "正在读取编辑者名单…"}</p>;
  return <fieldset className="ss-privacy__roster" disabled={busy}>
    <legend>分配填写行{header && " · 首行公开只读"}</legend>
    {panel === "import" && result?.assignments ?
      <AccountImporter sheet={sheet} width={width} height={rows} header={header} editors={editors}
        saved={initial} draft={result.assignments} cancel={() => setPanel(undefined)}
        append={entries => {
          update(format([...result.assignments!, ...entries].sort((a,b) => a.row - b.row)));
          setPanel(undefined);
        }} /> :
      panel === "progress" && inputs && !inputs.allColumns ? <>
        <RosterProgress sheet={sheet} assignments={initial} columns={inputs.columns} locate={locate} />
        <button type="button" onClick={() => setPanel(undefined)}>返回名单</button>
      </> : <>
    {editors.length > 0 ? <>
      <nav className="ss-roster-options">
        <button type="button" disabled={!result?.assignments} onClick={() => open("import")}>从账号列分配</button>
        {!!initial.length && inputs && !inputs.allColumns && <button type="button" disabled={text !== original}
          onClick={() => open("progress")}>查看填写进度</button>}
      </nav>
      <label htmlFor="ss-roster-entries">可逐行添加，或直接粘贴“行号、编辑者账号”两列</label>
      <div>
        <input type="number" aria-label="工作表行号" min={header ? 2 : 1} max={rows} value={line} onChange={e => setLine(e.target.value)} />
        <select aria-label="指定编辑者" value={account} onChange={e => setAccount(e.target.value)}>
          <option value="">选择编辑者</option>
          {editors.map(person => <option key={person}>{person}</option>)}
        </select>
        <button type="button" disabled={!account || !/^\d+$/.test(line) || +line < (header ? 2 : 1) || +line > rows}
          onClick={() => {
            update((text.trim() ? text.trimEnd() + "\n" : "") + line + "\t" + account);
            setLine(String(Math.min(rows, +line + 1)));
          }}>添加</button>
      </div>
      <textarea id="ss-roster-entries" aria-label="分配名单" spellCheck={false} autoComplete="off" rows={4} placeholder={"2\t账号A\n3\t账号B"}
        value={text} onChange={event => update(event.target.value)} />
    </> : <p>可先用空名单锁住所有数据行，再分享给编辑者，返回这里分配行。</p>}
    {result?.error ? <p role="alert">{result.error}</p> :
      <p>已分配 {result?.assignments?.length ?? 0} 行。删除名单中的一行会收回该行权限，内容保留。未分配行仅所有者可见。</p>}
    {changes && (changes.added + changes.reassigned + changes.removed > 0) &&
      <p role="status">新增 {changes.added} 行，改派 {changes.reassigned} 行，收回 {changes.removed} 行。
        {changes.reassigned > 0 && "改派后，新账号可以查看原有内容。"}</p>}
    <label><input type="checkbox" disabled={!result?.assignments} checked={confirmed}
      onChange={e => approve(e.target.checked ? { text, header } : undefined)} />已核对名单，允许指定账号查看和修改对应行的已有内容</label>
    </>}
  </fieldset>;
}
