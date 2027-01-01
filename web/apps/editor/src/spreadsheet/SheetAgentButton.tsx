import { useEffect, useRef, useState } from "react";
import type { AgentContextPayload } from "@agentbuff/shell";
import { TableProperties, X } from "lucide-react";
import { OfficeAgentButton } from "../chrome/OfficeAgentButton.js";

type Source = { sheetId: string; sheetName: string; range: string; count: number };
type Props = {
  context: () => AgentContextPayload;
  disabled: boolean;
  allowSources: boolean;
  sheetId: string;
  scope: string;
  onPrepared: () => void;
  notice: (message: string) => void;
};

// Keep coordinates only. Office reads them at handoff from the authorized revision.
export function SheetAgentButton({ context, disabled, allowSources, sheetId, scope, onPrepared, notice }: Props) {
  const [group, setGroup] = useState<{ scope: string; expires: number; sources: Source[] }>();
  const [open, setOpen] = useState(false);
  const box = useRef<HTMLDivElement>(null);
  const sources = group?.sources ?? [];
  const sameSheet = sources.some(item => item.sheetId === sheetId);
  useEffect(() => {
    if (!group) return;
    const clear = () => {
      setGroup(undefined);
      notice("只读来源已失效，请重新选择");
    };
    if (group.scope !== scope) { clear(); return; }
    const timer = window.setTimeout(clear, Math.max(0, group.expires - Date.now()));
    return () => window.clearTimeout(timer);
  }, [group, scope, notice]);
  useEffect(() => {
    if (!open) return;
    const outside = (event: PointerEvent) => {
      if (!box.current?.contains(event.target as Node)) setOpen(false);
    };
    const close = (event: KeyboardEvent) => { if (event.key === "Escape") setOpen(false); };
    document.addEventListener("pointerdown", outside);
    document.addEventListener("keydown", close);
    return () => {
      document.removeEventListener("pointerdown", outside);
      document.removeEventListener("keydown", close);
    };
  }, [open]);
  const add = () => {
    const meta = context().metadata;
    if (typeof meta?.sheetName !== "string" || typeof meta.range !== "string" ||
        !Array.isArray(meta.reviewCells) || !meta.reviewCells.length || meta.partialSelection) {
      notice("请选择完整可见的来源，最多 16 行、11 列");
      return;
    }
    const count = meta.reviewCells.length;
    if (sources.length >= 4 || sources.reduce((n, item) => n + item.count, count) > 176) {
      notice("最多添加 4 个来源，共 176 格");
      return;
    }
    if (sources.some(item => item.sheetId === sheetId && item.range === meta.range)) {
      notice("此来源已添加");
      return;
    }
    setGroup({ scope, expires: group?.expires ?? Date.now() + 300_000,
      sources: [...sources, { sheetId, sheetName: meta.sheetName, range: meta.range, count }] });
    setOpen(false);
    notice("已添加只读来源，请切到目标表，选中要修改的区域后点「问 Studio」");
  };
  const build = () => {
    const data = context();
    if (!group) return data;
    if (group.scope !== scope || group.expires <= Date.now()) throw new Error("只读来源已失效，请重新选择");
    if (!Array.isArray(data.metadata?.reviewCells) || !data.metadata.reviewCells.length) throw new Error("请先选择可见的目标单元格");
    return { ...data, metadata: { ...data.metadata, sourceRanges: sources.map(({sheetId, range}) => ({sheetId, range})) } };
  };

  return <>
    {(allowSources || group) && <div ref={box} className="oo-sheet-sources">
      <button type="button" className="editor__topbar-icon-btn" aria-expanded={open} aria-label="管理跨表来源"
        title={sameSheet ? "请切换到目标工作表" : "为 Studio 添加跨表只读来源"} onClick={() => setOpen(!open)}>
        <TableProperties size={16}/>{group && <strong>{sources.length}</strong>}
      </button>
      {open && <div className="oo-sheet-sources__panel" role="group" aria-label="跨表只读来源">
        <strong>跨表只读来源</strong>
        <p>先在明细表添加选区，再切到目标表。点击「问 Studio」会同时发送来源内容和目标选区，共限 1,200 字符。来源保留 5 分钟，版本变化后清空。</p>
        {sources.map((item, i) => <div key={i}>
          <bdi>{item.sheetName} · {item.range}</bdi>
          <button type="button" className="editor__topbar-icon-btn" aria-label={"移除来源 " + item.sheetName + " " + item.range}
            onClick={() => group && setGroup(sources.length === 1 ? undefined : { ...group, sources: sources.filter(s => s !== item) })}><X size={14}/></button>
        </div>)}
        <button type="button" className="btn btn--primary btn--sm" disabled={disabled || !allowSources} onClick={add}>将选区添加为只读来源</button>
        {sameSheet && <p>请切到另一张工作表选择修改目标。</p>}
      </div>}
    </div>}
    <OfficeAgentButton context={build} disabled={disabled || sameSheet || (!!group && !allowSources)}
      onPrepared={() => { setGroup(undefined); setOpen(false); onPrepared(); }}/>
  </>;
}
