import { CellIcon } from "./ConditionalIcons.js";
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { createPortal, flushSync } from "react-dom";
import type { GridRange } from "@open-office/schema/artifact";
import { cellRef, rangeRef } from "@open-office/spreadsheet-ui";
import { ViewerSecurity } from "../chrome/ViewerSecurity.js";
import { ChartSvg } from "./SpreadsheetChartPanel.js";
import { defaultPrintSettings, paginate, paperSize, type PrintSettings, type PrintTile, type Track } from "./spreadsheetPrintLayout.js";
import { printAccess, printData, type PrintChart, type PrintScope, type PrintSource, type PrintTable } from "./spreadsheetPrintData.js";
import "./spreadsheet-print.css";

type Access = Awaited<ReturnType<typeof printAccess>>;
type Page = { table: PrintTable; tile: PrintTile } | PrintChart;
type Props = { source: PrintSource; grid: boolean; close(): void };
type Prepared = { sections: Awaited<ReturnType<typeof printData>>; access: Access };
const message = (e: unknown) => e instanceof Error ? e.message : "无法准备打印，请检查网络和表格权限。";

function pageTracks(tracks: Track[]) {
  const positions = new Map(tracks.map(({index},i) => [index,i]));
  const css = tracks.map(t => t.size + "px").join(" ");
  const size = tracks.reduce((s,t) => s+t.size,0);
  const end = (from: number, last: number) => {
    let n = from + 1;
    while (n < tracks.length && tracks[n].index <= last) n++;
    return n;
  };
  return { positions, css, size, end };
}

function TablePage({ table, tile, grid }: {table: PrintTable; tile: PrintTile; grid: boolean}) {
  const {rows,columns,scale} = tile;
  const x = pageTracks(columns), y = pageTracks(rows);
  const locate = (r: GridRange) => {
    const left = x.positions.get(r.startColumn), top = y.positions.get(r.startRow);
    if (left === undefined || top === undefined) return;
    const right = x.end(left,r.endColumn), bottom = y.end(top,r.endRow);
    const area = (top+1)+" / "+(left+1)+" / "+(bottom+1)+" / "+(right+1);
    return { left, top, right, bottom, area };
  };
  const spans = new Map<number,string>();
  for (const range of table.merges) {
    const rect = locate(range);
    if (!rect) continue;
    for (let r = rect.top; r < rect.bottom; r++) for (let c = rect.left; c < rect.right; c++) {
      spans.set(r*columns.length+c, r === rect.top && c === rect.left ? rect.area : "");
    }
  }
  return <div className="ss-print__grid" data-lines={grid} style={{
    transform:"scale("+scale+")", transformOrigin:"top left", gridTemplateColumns:x.css, gridTemplateRows:y.css,
    width:x.size, height:y.size,
  }}>
    {rows.map(({index:r},i) => columns.map(({index:c},j) => {
      const k = i*columns.length+j, merge = spans.get(k);
      if (merge === "") return null;
      return <div className="ss-print__cell" key={k} data-address={cellRef(r,c)}
        style={{gridArea:merge ?? (i+1)+" / "+(j+1),...table.style(r,c)}}>
        {table.visual?.(r,c)?.icon && <CellIcon visual={table.visual(r,c)}/>}
        <span>{table.text(r,c)}</span>
      </div>;
    }))}
    {table.pictures.map(({anchor,url},i) => {
      const rect = locate(anchor);
      return rect && <img key={i} style={{gridArea:rect.area}} src={url} alt="工作表图片" />;
    })}
  </div>;
}

function PrintPage({page,index,count,settings,access}: {
  page: Page; index: number; count: number; settings: PrintSettings; access: Access;
}) {
  const paper = paperSize(settings);
  const name = "table" in page ? page.table.name : page.name;
  return <article className="ss-print__page" style={{width:paper.width,height:paper.height,padding:paper.inset}}>
    <div className="ss-print__content" style={{height:paper.innerHeight}}>
      {"table" in page ? <TablePage {...page} grid={settings.grid}/> :
        <ChartSvg chart={page.chart} dataset={page.dataset} aspect={paper.innerWidth/paper.innerHeight}/>}
    </div>
    {settings.footer && <footer><span>{name}</span><span>{index+1} / {count}</span></footer>}
    {access.watermark && <ViewerSecurity policy={access.security} account={access.watermark} notice={false}/>}
  </article>;
}

function pagesFor(prepared: Prepared | undefined, settings: PrintSettings) {
  const pages: Page[] = [];
  try {
    let count = 0;
    for (const section of prepared?.sections ?? []) {
      if ("chart" in section) pages.push(section);
      else for (const tile of paginate(section,settings)) {
        count += tile.rows.length * tile.columns.length;
        pages.push({table:section,tile});
      }
      if (pages.length > 500 || count > 200_000) throw new Error("分页后内容过多，请缩小区域或减少重复表头。");
    }
    return {pages};
  } catch (e) { return {pages:[], error:message(e)}; }
}

export function usePrintShortcut(openPrint: () => void) {
  useEffect(() => {
    const shortcut = (e: KeyboardEvent) => {
      if (e.defaultPrevented || e.altKey || !(e.ctrlKey || e.metaKey) || e.key.toLowerCase() !== "p" ||
        document.querySelector("dialog[open]")) return;
      e.preventDefault();
      openPrint();
    };
    window.addEventListener("keydown",shortcut);
    return () => window.removeEventListener("keydown",shortcut);
  });
}

export function SpreadsheetPrint({source,grid,close}: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const viewport = useRef<HTMLDivElement>(null);
  const [scope,setScope] = useState<PrintScope>("sheet");
  const [settings,set] = useState<PrintSettings>({...defaultPrintSettings,grid});
  const [prepared,ready] = useState<Prepared>();
  const [problem,fail] = useState("");
  const [printing,busy] = useState(false);
  const [output,publish] = useState(false);
  const [index,go] = useState(0);
  const [autoZoom,scale] = useState(0.5);
  const [manualZoom,magnify] = useState(0);
  const zoom = manualZoom || autoZoom;
  const {pages,error} = useMemo(() => pagesFor(prepared,settings),[prepared,settings]);
  const paper = paperSize(settings);
  const page = pages[index];
  const access = prepared?.access;
  const controller = useRef<AbortController>();
  const patch = (next: Partial<PrintSettings>) => { set(s=>({...s,...next})); go(0); publish(false); };
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    const after = () => publish(false);
    window.addEventListener("afterprint", after);
    return () => { node.close(); window.removeEventListener("afterprint",after); };
  },[]);
  useLayoutEffect(() => {
    const el = viewport.current!;
    const measure = () => scale(Math.max(0.05,Math.min(1,(el.clientWidth-48)/paper.width,(el.clientHeight-48)/paper.height)));
    const observer = new ResizeObserver(measure);
    measure(); observer.observe(el);
    return () => observer.disconnect();
  },[paper.width,paper.height]);
  useEffect(() => {
    const cancel = new AbortController();
    controller.current = cancel;
    const urls: string[] = [];
    ready(undefined); fail(""); go(0); publish(false);
    void (async () => {
      const access = await printAccess(source);
      cancel.signal.throwIfAborted();
      const sections = await printData(source,scope,cancel.signal,urls);
      if (!cancel.signal.aborted) ready({access,sections});
    })().catch(e => { if (!cancel.signal.aborted) fail(message(e)); });
    return () => { cancel.abort(); for (const url of urls) URL.revokeObjectURL(url); };
  },[source,scope]);

  useLayoutEffect(() => { viewport.current?.scrollTo(0,0); }, [index,scope,settings]);

  const print = async () => {
    const signal = controller.current?.signal;
    if (!access || !page || printing || !signal || signal.aborted) return;
    busy(true);
    try {
      await document.fonts.ready;
      const current = await printAccess(source);
      signal.throwIfAborted();
      if (current.watermark !== access.watermark || JSON.stringify(current.security) !== JSON.stringify(access.security))
        throw new Error("安全设置已更改，请重新预览。");
      flushSync(() => publish(true));
      await Promise.all([...document.querySelectorAll<HTMLImageElement>(".ss-print-output img")].map(img => img.decode()));
      signal.throwIfAborted();
      window.print();
    } catch (e) {
      if (!signal.aborted) { publish(false); ready(undefined); fail(message(e)); }
    } finally { if (!signal.aborted) busy(false); }
  };
  const lowScale = pages.some(p => "tile" in p && p.tile.scale < 0.5);
  return createPortal(<>
    <dialog ref={dialog} aria-label="打印预览" className="ss-print" onCancel={e => {e.preventDefault();close();}}
      onKeyDown={e => {
        e.stopPropagation();
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "p") {e.preventDefault(); void print();}
      }}>
      <header><strong>打印预览</strong><span>{access?.title}</span><button type="button" aria-label="关闭打印预览" onClick={close}>×</button></header>
      <div className="ss-print__main">
        <section>
          <div className="ss-print__viewport" ref={viewport}>
            {problem || error ? <p role="alert">{problem || error}</p> : access && page ?
              <div className="ss-print__sample" style={{zoom}}><PrintPage page={page} index={index} count={pages.length} settings={settings} access={access}/></div>
              : <p role="status">正在准备打印内容…</p>}
          </div>
          <nav aria-label="预览翻页">
            <button disabled={index<=0} onClick={()=>go(index-1)}>上一页</button>
            <label><input key={index+"/"+pages.length} aria-label="预览页码" inputMode="numeric" defaultValue={pages.length ? index+1 : ""}
              disabled={!pages.length} onFocus={e=>e.target.select()} onKeyDown={e=>{if(e.key==="Enter")e.currentTarget.blur();}}
              onBlur={e=>{
                const n=Number(e.target.value);
                if (Number.isInteger(n) && n>=1 && n<=pages.length) go(n-1);
                else e.target.value=String(index+1);
              }}/> / {pages.length}</label>
            <button disabled={index+1>=pages.length} onClick={()=>go(index+1)}>下一页</button>
            <select aria-label="预览比例" value={manualZoom} onChange={e=>magnify(Number(e.target.value))}>
              <option value={0}>整页</option>
              {[0.5,0.75,1,1.5,2].map(z=><option key={z} value={z}>{Math.round(z*100)}%</option>)}
            </select>
          </nav>
        </section>
        <aside>
          <fieldset disabled={printing}>
            <label>打印范围<select value={scope} onChange={e=>setScope(e.target.value as PrintScope)}>
              <option value="sheet">当前工作表</option>
              <option value="selection" disabled={!source.areas.length}>选定区域</option>
              <option value="book">整个工作簿（可见工作表）</option>
            </select></label>
            {scope === "selection" && <small>{source.areas.map(rangeRef).join("、")}</small>}
            <label>纸张大小<select value={settings.paper} onChange={e=>patch({paper:e.target.value as PrintSettings["paper"]})}>
              <option>A4</option><option>A3</option><option>Letter</option>
            </select></label>
            <label>纸张方向<select value={settings.landscape ? "横向":"纵向"} onChange={e=>patch({landscape:e.target.value==="横向"})}>
              <option>纵向</option><option>横向</option>
            </select></label>
            <label>页边距<select value={settings.margin} onChange={e=>patch({margin:Number(e.target.value)})}>
              <option value={12}>常规（12 毫米）</option><option value={6}>窄（6 毫米）</option><option value={20}>宽（20 毫米）</option>
            </select></label>
            <label>缩放<select value={settings.fit} onChange={e=>patch({fit:e.target.value as PrintSettings["fit"]})}>
              <option value="width">将所有列调整为一页</option><option value="page">将表格调整为一页</option><option value="actual">按原始尺寸分页</option>
            </select></label>
            <label>重复标题<select value={settings.header} onChange={e=>patch({header:e.target.value as PrintSettings["header"]})}>
              <option value="none">不重复</option><option value="first">重复范围首行</option><option value="frozen">重复冻结行列</option>
            </select></label>
            <label><input type="checkbox" checked={settings.grid} onChange={e=>patch({grid:e.target.checked})}/>打印网格线</label>
            <label><input type="checkbox" checked={settings.footer} onChange={e=>patch({footer:e.target.checked})}/>显示表名和页码</label>
            {pages.some(p=>"chart" in p) && <small>图表单独分页。</small>}
            {lowScale && <small>缩放低于 50%，可改用原始尺寸分页。</small>}
          </fieldset>
          <div className="ss-print__actions"><button onClick={close}>取消</button>
            <button className="ss-print__submit" disabled={!page || printing} onClick={()=>void print()}>打印 / 另存 PDF</button></div>
        </aside>
      </div>
    </dialog>
    {output && access && <div className="ss-print-output">
      <style>{"@media print { @page { size: "+settings.paper+(settings.landscape?" landscape":" portrait")+"; margin: 0; } }"}</style>
      {pages.map((p,i)=><PrintPage key={i} page={p} index={i} count={pages.length} settings={settings} access={access}/>)}
    </div>}
  </>,document.body);
}
