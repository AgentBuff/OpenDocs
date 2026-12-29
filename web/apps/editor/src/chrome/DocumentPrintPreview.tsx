import { anchorOffset, type Floating } from "../blocks/shapes/floating.js";
import { parityBlank, sectionFlows } from "../runtime/sectionLayout.js";
import { layoutProjectedTabs } from "../blocks/paragraphTabs.js";
import { paginateColumns } from "../runtime/printColumns.js";
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { PageNumberFormat } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { paperMetrics, PreviewPaper, resolveTocPages, usePreviewPrint, type PreviewPage } from "../runtime/printPreviewPages.js";
import { projectPrintSection } from "../interaction/documentSelection.js";
import { measureDocumentPages } from "../runtime/documentPagination.js";
import "./document-print-preview.css";

export function DocumentPrintPreview({ session, onClose, ofdSource, printOnOpen = false }: {
  session: BlockSessionApi; onClose: () => void; printOnOpen?: boolean;
  ofdSource?: { id: string; title: string; auto?: boolean };
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const measurement = useRef<HTMLDivElement>(null);
  const viewport = useRef<HTMLDivElement>(null);
  const [availableWidth, setAvailableWidth] = useState(0);
  const [requested, setRequested] = useState(0);
  const [pages, setPages] = useState<PreviewPage[]>([]);
  // Printing needs the mounted measurement nodes even if React has not
  // committed the corresponding screen preview yet.
  const measuredPages = useRef<readonly PreviewPage[]>([]);
  const [layoutError, setLayoutError] = useState("");
  const { readDocumentModel, printProjection, assetUrl } = session;
  const input = useMemo(() => {
    const model = readDocumentModel();
    const projection = printProjection();
    return model && projection ? { model, projection } : null;
  }, [readDocumentModel, printProjection, session.state.revision, session.snapshot]);

  useLayoutEffect(() => {
    const element = dialog.current!;
    if (element.showModal) element.showModal();
    else element.open = true;
    return () => { if (element.open) element.close?.(); };
  }, []);

  useLayoutEffect(() => {
    const host = viewport.current!;
    const resize = () => setAvailableWidth(host.clientWidth);
    resize();
    const observer = typeof ResizeObserver !== "undefined" ? new ResizeObserver(resize) : null;
    observer?.observe(host);
    return () => observer?.disconnect();
  }, []);

  useLayoutEffect(() => {
    const host = measurement.current!;
    measuredPages.current = [];
    host.inert = true;
    if (!input) { setPages([]); setLayoutError("无法读取文档。"); return; }
    const { model, projection } = input;
    const graphics = new Set(model.blocks.filter(block => ["image","table"].includes(block.kind.type)).map(block => block.id));
    const flows = sectionFlows(projection.sections, id => graphics.has(id));
    const sections = flows.map((section, index) => {
      const metrics = paperMetrics(section);
      const flow = projectPrintSection(model, section.rootBlockIds, assetUrl, index === flows.length - 1, projection.generatedReferences);
      if (section.appearance?.shading.toUpperCase() === "#1E2430") flow.style.color = "#E5E7EB";
      flow.classList.add("document-preview__flow");
      flow.style.width = `${metrics.bodyWidth}px`;
      flow.style.setProperty("--preview-body-height", `${metrics.bodyHeight}px`);
      for (const node of flow.children) {
        if (node instanceof HTMLElement && section.fullWidth.has(node.dataset.blockId ?? "")) node.dataset.fullWidth = "true";
        if (node instanceof HTMLElement && section.columnStarts.has(node.dataset.blockId ?? "")) node.style.breakBefore = "column";
      }
      return { flow, metrics, section, blank: flow.cloneNode(false) as HTMLElement };
    });
    if (sections.some(({ metrics }) => metrics.bodyWidth < 1 || metrics.bodyHeight < 1)) {
      setPages([]);
      setLayoutError("页边距没有留下足够的正文空间，请调整页面设置。");
      return;
    }
    host.replaceChildren(...sections.flatMap(({flow, blank}) => [flow, blank]));
    let live = true;
    let frame = 0;
    const measure = () => {
      if (window.matchMedia?.("print").matches) return;
      layoutProjectedTabs(host);
      const next: PreviewPage[] = [];
      let number = 1;
      let format: PageNumberFormat = "decimal";
      for (const { flow, section, metrics, blank } of sections) {
        if (parityBlank(section.breakType, next.length + 1)) {
          next.push({ flow: blank, section: { ...section, header: null, footer: null, rootBlockIds: [] },
            start: 0, end: metrics.bodyHeight, first: false, number: number++, format });
        }
        if (section.pageNumbering) {
          number = section.pageNumbering.startAt;
          format = section.pageNumbering.format;
        }
        const layout = section.appearance?.columns ?? "single";
        for (const node of flow.querySelectorAll<HTMLElement>("[data-shape-floating]")) {
          const anchor=JSON.parse(node.dataset.shapeFloating!) as Floating;
          node.style.top="0px";
          node.style.left="0px";
          const origin=flow.getBoundingClientRect(),rect=node.getBoundingClientRect();
          const y=rect.top-origin.top;
          const top=Math.floor(Math.max(0,y)/metrics.bodyHeight)*metrics.bodyHeight;
          const pos=anchorOffset(anchor,rect.width,rect.height,
            {left:rect.left-origin.left,top:y,width:metrics.bodyWidth,height:rect.height},
            {left:0,top,width:metrics.bodyWidth,height:metrics.bodyHeight},
            {left:-metrics.left,top:top-metrics.top,width:metrics.width,height:metrics.height});
          node.style.left=pos.x+"px";
          node.style.top=pos.y+"px";
        }
        const intervals = layout === "single" ? measureDocumentPages(flow, metrics.bodyHeight)
          : paginateColumns(flow, layout, metrics.bodyHeight).map(columnBody => ({
            start: 0, end: metrics.bodyHeight, columnBody,
          }));
        for (const [index, interval] of intervals.entries()) {
          next.push({ ...interval, flow, section, number: number++, first: index === 0, format });
        }
      }
      resolveTocPages(next);
      setLayoutError("");
      measuredPages.current = next;
      setPages(next);
      setRequested(current => Math.max(0, Math.min(current, next.length - 1)));
    };
    const schedule = () => {
      if (!live || frame) return;
      frame = requestAnimationFrame(() => { frame = 0; if (live) measure(); });
    };
    measure();
    const observer = typeof ResizeObserver !== "undefined" ? new ResizeObserver(schedule) : null;
    sections.forEach(section => observer?.observe(section.flow));
    host.addEventListener("load", schedule, true);
    host.addEventListener("error", schedule, true);
    void document.fonts?.ready.then(schedule);
    document.fonts?.addEventListener("loadingdone", schedule);
    return () => {
      live = false;
      if (frame) cancelAnimationFrame(frame);
      observer?.disconnect();
      host.removeEventListener("load", schedule, true);
      host.removeEventListener("error", schedule, true);
      document.fonts?.removeEventListener("loadingdone", schedule);
      measuredPages.current = [];
      host.replaceChildren();
    };
  }, [input, assetUrl]);

  const current = Math.min(requested, pages.length - 1);
  const page = pages[current];
  const paper = page && paperMetrics(page.section);
  const scale = paper && availableWidth > 0 ? Math.min(1, Math.max(1, availableWidth - 24) / paper.width) : 1;
  const prev = () => setRequested(Math.max(0, current - 1));
  const next = () => setRequested(Math.min(pages.length - 1, current + 1));
  const { print, printing, printError } = usePreviewPrint(measuredPages);
  const openedPrint = useRef(false);
  useEffect(() => {
    if ((printOnOpen || ofdSource?.auto) && page && !openedPrint.current) {
      openedPrint.current = true;
      void print(ofdSource?.auto ? ofdSource : undefined);
    }
  }, [page, print, printOnOpen, ofdSource]);
  useLayoutEffect(() => { if (viewport.current) viewport.current.scrollTop = 0; }, [current]);

  return <dialog className="document-preview" aria-label="分页预览" ref={dialog}
    onCancel={event => { event.preventDefault(); onClose(); }}
    onKeyDown={event => {
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "p") {
        event.preventDefault();
        if (page && !printing) void print();
        return;
      }
      if (event.key === "ArrowLeft" && current > 0) { event.preventDefault(); prev(); }
      if (event.key === "ArrowRight" && current + 1 < pages.length) { event.preventDefault(); next(); }
    }}>
    <header className="document-preview__toolbar">
      <strong>分页预览</strong>
      <nav aria-label="预览翻页">
        <button type="button" className="btn btn--ghost btn--sm" disabled={current <= 0} onClick={prev}>上一页</button>
        <span role="status">{page ? `第 ${current + 1} / ${pages.length} 页` : layoutError || "正在分页…"}</span>
        <button type="button" className="btn btn--ghost btn--sm" disabled={!page || current + 1 === pages.length} onClick={next}>下一页</button>
      </nav>
      <div className="document-preview__actions">
        <button type="button" className="btn btn--ghost btn--sm" disabled={!page || printing} onClick={() => void print()}>打印 / 另存 PDF</button>
        {ofdSource && <button type="button" className="btn btn--ghost btn--sm" disabled={!page || printing} onClick={() => void print(ofdSource)}>导出 OFD</button>}
        <button type="button" className="btn btn--ghost btn--sm" autoFocus onClick={onClose}>关闭</button>
      </div>
    </header>
    {printError && <p className="alert" role="alert">{printError}</p>}
    <div className="document-preview__viewport" ref={viewport} onKeyDown={event => {
      if (event.key !== "Enter") return;
      const link = (event.target as Element).closest<HTMLElement>("[data-toc-page]");
      if (link) { event.preventDefault(); link.click(); }
    }} onClick={event => {
      const link = (event.target as Element).closest<HTMLElement>("[data-toc-target]");
      if (!link) return;
      event.preventDefault();
      const destination = Number(link.dataset.tocPage);
      if (pages[destination]) setRequested(destination);
    }}>
      {page && paper && <div className="document-preview__frame" style={{ width: paper.width * scale, height: paper.height * scale }}>
        <PreviewPaper page={page} index={current} total={pages.length} scale={scale} />
      </div>}
    </div>
    <div className="document-preview__measure" aria-hidden="true" ref={measurement} />
  </dialog>;
}
