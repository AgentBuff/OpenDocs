import { useMemo, useState } from "react";
import { cellRef, columnToLetters } from "@open-office/spreadsheet-ui";
import type { SheetModel } from "@open-office/schema/artifact";
import type { RowAssignment } from "../api.js";
import { accountRange, matchAccounts, rosterProgress } from "./rosterTools.js";
import "./roster-tools.css";

const pageSize = 8;
function Pages({ count, page, change }: { count: number; page: number; change(n: number): void }) {
  if (count <= pageSize) return null;
  const pages = Math.ceil(count / pageSize);
  return <nav aria-label="名单分页">
    <button type="button" disabled={!page} onClick={() => change(page-1)}>上一页</button>
    <span>{page+1} / {pages}</span>
    <button type="button" disabled={page+1 >= pages} onClick={() => change(page+1)}>下一页</button>
  </nav>;
}

export function AccountImporter({ sheet, width, height, header, editors, saved, draft, append, cancel }: {
  sheet: SheetModel; width: number; height: number; header: boolean; editors: string[];
  saved: RowAssignment[]; draft: RowAssignment[]; append(rows: RowAssignment[]): void; cancel(): void;
}) {
  const [text, setText] = useState("");
  const [page, setPage] = useState(0);
  const [selected, select] = useState(new Set<number>());
  const range = useMemo(() => accountRange(text, width, height, header), [text, width, height, header]);
  const result = useMemo(() => range && matchAccounts(sheet.cells, range, editors, saved, draft),
    [sheet.cells, range, editors, saved, draft]);
  const matches = result?.matches ?? [];
  const available = result?.available ?? 0;
  return <section className="ss-roster-tools" aria-label="从账号列分配">
    <label>账号列或范围<input aria-label="账号列或范围" type="text" spellCheck={false} autoComplete="off"
      placeholder="如 A 或 A2:A50" value={text} onKeyDown={e => { if (e.key === "Enter") e.preventDefault(); }}
      onChange={e => { setText(e.target.value); select(new Set()); setPage(0); }} /></label>
    <p>请使用可信的账号列，建议将其设为只读。按原始行号匹配编辑者账号，包含隐藏和筛选掉的行。跳过空白{header && "和公开表头"}。</p>
    {text && !range && <p role="alert">请输入工作表内的单列或连续单列范围。</p>}
    {range && <><p role="status">可添加 {available} 行，跳过 {matches.length - available} 行。账号须为完全匹配的文本。</p>
      {available > 0 && <label><input type="checkbox" checked={selected.size === available}
        onChange={e => select(e.target.checked ? new Set(matches.filter(m => m.userId).map(m => m.row)) : new Set())} />
        选择全部匹配行（共 {available} 行）</label>}
      <ul>{matches.slice(page*pageSize, (page+1)*pageSize).map(({ row, userId, reason }) =>
        <li key={row}>{userId ? <label><input type="checkbox" checked={selected.has(row)} onChange={e => {
          const next = new Set(selected);
          if (e.target.checked) next.add(row); else next.delete(row);
          select(next);
        }} /><span>{cellRef(row, range.column)}</span><bdi>{userId}</bdi></label> :
          <span>{cellRef(row, range.column)} · {reason}</span>}</li>)}</ul>
      <Pages count={matches.length} page={page} change={setPage} />
    </>}
    <nav>
      <button type="button" onClick={cancel}>返回名单</button>
      <button type="button" disabled={!selected.size} onClick={() => append(matches.flatMap(({row, userId}) =>
        userId && selected.has(row) ? [{row, userId}] : []))}>加入名单（{selected.size}）</button>
    </nav>
  </section>;
}

const states = { empty: "未填", partial: "部分已填", full: "已填满" };
type Status = keyof typeof states;

export function RosterProgress({ sheet, assignments, columns, locate }: {
  sheet: SheetModel; assignments: RowAssignment[]; columns: number[]; locate(row: number, column: number): void;
}) {
  const [query, setQuery] = useState("");
  const [status, setStatus] = useState<Status | "all">("all");
  const [page, setPage] = useState(0);
  const { rows, totals } = useMemo(() => rosterProgress(sheet.cells, assignments, columns), [sheet.cells, assignments, columns]);
  const visible = useMemo(() => rows.filter(item => (status === "all" || status === item.state) &&
    item.userId.toLowerCase().includes(query.trim().toLowerCase())), [rows, status, query]);
  return <section className="ss-roster-tools" aria-label="填写进度">
    <strong>填写进度 · {assignments.length} 行</strong>
    <p>按已保存名单和指定填写列统计，已有数据和公式计为已填。账号可能有多行。此处不判断提交状态或内容是否正确。</p>
    <nav>{(["all", "empty", "partial", "full"] as const).map(key =>
      <button type="button" key={key} aria-pressed={key === status} onClick={() => { setStatus(key); setPage(0); }}>
        {key === "all" ? "全部" : states[key] + " " + totals[key]}</button>)}</nav>
    <input type="search" aria-label="按账号筛选进度" placeholder="搜索编辑者账号" value={query}
      onKeyDown={e => { if (e.key === "Enter") e.preventDefault(); }} onChange={e => { setQuery(e.target.value); setPage(0); }} />
    <ul>{visible.slice(page*pageSize, (page+1)*pageSize).map(({ row, userId, next, count }) =>
      <li key={row}><span>第 {row+1} 行 · <bdi>{userId}</bdi></span><small>{count}/{columns.length}</small>
        {next == null ? <small>已填满</small> : <button type="button" onClick={() => locate(row, next)}
          aria-label={"定位空白 " + cellRef(row, next)}>定位 {columnToLetters(next)}{row+1}</button>}</li>)}</ul>
    {!visible.length && <p role="status">没有符合条件的行。</p>}
    <Pages count={visible.length} page={page} change={setPage} />
  </section>;
}
