import { createContext, useContext, useEffect, useState } from "react";
import { smartRelation, type SmartField } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { mentionCandidates } from "../reviews/ReviewCommentInput.js";
import { checkRangeAccess } from "./RangeWindow.js";
import { display, records } from "./smartTable.js";

export const SmartSource = createContext({ id: "", owner: false });
type Option = { value: string; label: string };
type Props = { field: SmartField; value: string; change(value: string): void; readonly: boolean };

export function relationLabel(value: unknown) {
  const link = smartRelation(value);
  return link ? link.book.slice(0, 8) + " · 表 " + (link.sheet + 1) + " · 第 " + (link.row + 1) + " 行 · v" + link.revision : "";
}

async function readSource(book: string) {
  const access = await checkRangeAccess(book);
  const { artifact } = await api.getArtifact(book);
  if (artifact.payload.kind !== "spreadsheet") throw new Error();
  const confirm = await checkRangeAccess(book);
  if (confirm.security.version !== access.security.version || confirm.role !== access.role ||
      confirm.watermark !== access.watermark) throw new Error();
  const sheets = artifact.payload.data.sheets.flatMap((sheet, index) => {
    const table = sheet.metadata.smartTable;
    if (!table || (sheet.metadata.visibility && sheet.metadata.visibility !== "visible")) return [];
    const column = table.fields.findIndex(f => f.kind === "text");
    const rows = records(sheet).map(({ row, values }) => {
      // Protected labels never leave the source's watermarked viewer.
      const text = column < 0 || access.watermark ? "" : display(values[column]).slice(0, 64);
      return { value: book + "@" + artifact.revision + ":" + index + ":" + row,
        label: "第 " + (row + 1) + " 行" + (text ? " · " + text : "") };
    });
    return [{ index, name: sheet.name, id: sheet.id, rows }];
  });
  return { book, sheets, revision: artifact.revision, role: access.role };
}

export function SmartReference({ field, value, change, readonly }: Props) {
  const { id, owner } = useContext(SmartSource);
  const relation = field.kind === "relation";
  const existing = relation ? smartRelation(value) : null;
  const [options, list] = useState<Option[]>([]);
  const [book, pick] = useState("");
  const [index, select] = useState(existing?.sheet ?? 0);
  const [source, show] = useState<Awaited<ReturnType<typeof readSource>>>();
  const [error, report] = useState("");
  const [attempt, refresh] = useState(0);
  const [term, search] = useState("");
  useEffect(() => {
    let live = true;
    list([]);
    show(undefined);
    report("");
    async function load() {
      try {
        const choices = relation
          ? (await api.linkTargets()).filter(t => t.kind === "spreadsheet" && t.artifactId !== id)
            .map(t => ({ value: t.artifactId, label: t.title + " · " + t.artifactId.slice(0, 8) }))
          : (await mentionCandidates(id, owner)).map(p => ({
            value: p.id, label: [p.name, p.department, "@" + p.id].filter(Boolean).join(" · "),
          }));
        if (!live) return;
        list(choices);
        if (!book) return;
        if (!choices.some(o => o.value === book)) throw new Error();
        const result = await readSource(book);
        if (!live) return;
        show(result);
        if (!result.sheets.length) report("没有可关联的智能工作表。");
        else select(current => result.sheets.some(s => s.index === current) ? current : result.sheets[0]!.index);
      } catch {
        if (live) report(relation ? "无法访问源表，请检查权限或重新选择。" : "无法读取成员，请刷新重试。");
      }
    }
    void load();
    const recheck = () => refresh(n => n + 1);
    window.addEventListener("focus", recheck);
    const timer = book ? window.setInterval(recheck, 30000) : undefined;
    return () => { live = false; window.removeEventListener("focus", recheck); clearInterval(timer); };
  }, [id, owner, relation, book, attempt]);
  const sheet = source?.sheets.find(s => s.index === index);
  const available = sheet?.rows.some(row => row.value === value);
  const matches = sheet?.rows.filter(o => o.label.toLowerCase().includes(term.trim().toLowerCase())) ?? [];
  const choices = matches.slice(0, 200);
  const current = sheet?.rows.find(o => o.value === value);
  if (current && !choices.includes(current)) choices.unshift(current);
  return <fieldset className="st-reference">
    <legend>{field.name}</legend>
    {existing && <div>
      <span>{relationLabel(value)}</span>
      <button type="button" onClick={() => {
        pick(existing.book); select(existing.sheet); refresh(n => n + 1); search("");
      }}>核对关联</button>
      {!readonly && <button type="button" onClick={() => { change(""); pick(""); }}>解除关联</button>}
    </div>}
    {!relation && <select aria-label={field.name} value={value} disabled={readonly} onChange={e => change(e.target.value)}>
      <option value="">未指定成员</option>
      {value && !options.some(o => o.value === value) && <option value={value} disabled>@{value}（不在可选列表）</option>}
      {options.map(o => <option value={o.value} key={o.value}>{o.label}</option>)}
    </select>}
    {relation && (!readonly || book) && <>
      <select aria-label={field.name + " · 来源工作簿"} value={book} disabled={readonly}
        onChange={e => { pick(e.target.value); search(""); select(0); }}>
        <option value="">选择来源工作簿</option>
        {options.map(o => <option value={o.value} key={o.value}>{o.label}</option>)}
      </select>
      {source && source.book === book && sheet && <>
        <select aria-label={field.name + " · 工作表"} value={index} disabled={readonly}
          onChange={e => { select(Number(e.target.value)); search(""); }}>
          {source.sheets.map(s => <option value={s.index} key={s.id}>{s.name}</option>)}
        </select>
        {existing?.book === book && !available && <span role="status">原关联已变化，请重新选择记录。</span>}
        {!readonly && <input type="search" aria-label={field.name + " · 搜索记录"} placeholder="按行号或首个文本字段查找"
          value={term} onChange={e => search(e.target.value)} />}
        <select aria-label={field.name + " · 记录"} value={available ? value : ""} disabled={readonly}
          onChange={e => change(e.target.value)}>
          <option value="">选择记录</option>
          {choices.map(row => <option value={row.value} key={row.value}>{row.label}</option>)}
        </select>
        {matches.length > 200 && <span>仅显示前 200 条，请搜索缩小范围。</span>}
        {available && <a href={"?" + new URLSearchParams({ doc: book, smartSheet: sheet.id,
          ...(source.role === "owner" ? {} : { shared: "1" }) })} target="_blank" rel="noopener noreferrer">打开源表</a>}
      </>}
    </>}
    {error && <span role="alert">{error}<button type="button" onClick={() => refresh(n => n + 1)}>刷新</button></span>}
  </fieldset>;
}

export function referenceOptions(fields: SmartField[], rows: { values: unknown[] }[], column: number, query: string) {
  const kind = fields[column].kind;
  const values = kind === "member" || kind === "relation"
    ? [...new Set([query, ...rows.map(row => display(row.values[column]))].filter(Boolean))]
    : fields[column].options;
  return values.map(value => <option value={value} key={value}>
    {kind === "relation" ? relationLabel(value) : kind === "member" ? "@" + value : value}
  </option>);
}
