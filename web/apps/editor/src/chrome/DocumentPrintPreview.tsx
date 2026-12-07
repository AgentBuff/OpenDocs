import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { PageNumberFormat } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { paperMetrics, PreviewPaper, usePreviewPrint, type PreviewPage } from "../runtime/printPreviewPages.js";
import { projectPrintSection } from "../interaction/documentSelection.js";
import { measureDocumentPages } from "../runtime/documentPagination.js";
import "./document-print-preview.css";

export function DocumentPrintPreview({ session, onClose, printOnOpen = false }: {
  session: BlockSessionApi; onClose: () => void; printOnOpen?: boolean;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const measurement = useRef<HTMLDivElement>(null);
  const viewport = useRef<HTMLDivElement>(null);
  const [availableWidth, setAvailableWidth] = useState(0);
  const [requested, setRequested] = useState(0);
  const [pages, setPages] = useState<PreviewPage[]>([]);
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
    host.inert = true;
    if (!input) { setPages([]); setLayoutError("无法读取文档。"); return; }
    const { model, projection } = input;
    const sections = projection.sections.map((section, index) => {
      const metrics = paperMetrics(section);
      const flow = projectPrintSection(model, section.rootBlockIds, assetUrl, index === projection.sections.length - 1, projection.generatedReferences);
      flow.classList.add("document-preview__flow");
      flow.style.width = `${metrics.bodyWidth}px`;
      flow.style.setProperty("--preview-body-height", `${metrics.bodyHeight}px`);
      return { flow, metrics, section };
    });
    if (sections.some(({ metrics }) => metrics.bodyWidth < 1 || metrics.bodyHeight < 1)) {
      setPages([]);
      setLayoutError("页边距没有留下足够的正文空间，请调整页面设置。");
      return;
    }
    host.replaceChildren(...sections.map(section => section.flow));
    let live = true;
    let frame = 0;
    const measure = () => {
      if (window.matchMedia?.("print").matches) return;
      const next: PreviewPage[] = [];
      let number = 1;
      let format: PageNumberFormat = "decimal";
      for (const { flow, section, metrics } of sections) {
        if (section.pageNumbering) {
          number = section.pageNumbering.startAt;
          format = section.pageNumbering.format;
        }
        for (const [index, interval] of measureDocumentPages(flow, metrics.bodyHeight).entries()) {
          next.push({ ...interval, flow, section, number: number++, first: index === 0, format });
        }
      }
      setLayoutError("");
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
      host.replaceChildren();
    };
  }, [input, assetUrl]);

  const current = Math.min(requested, pages.length - 1);
  const page = pages[current];
  const paper = page && paperMetrics(page.section);
  const scale = paper && availableWidth > 0 ? Math.min(1, Math.max(1, availableWidth - 24) / paper.width) : 1;
  const prev = () => setRequested(Math.max(0, current - 1));
  const next = () => setRequested(Math.min(pages.length - 1, current + 1));
  const { print, printing, printError } = usePreviewPrint(pages);
  const openedPrint = useRef(false);
  useEffect(() => {
    if (printOnOpen && page && !openedPrint.current) {
      openedPrint.current = true;
      void print();
    }
  }, [page, print, printOnOpen]);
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
        <button type="button" className="btn btn--ghost btn--sm" autoFocus onClick={onClose}>关闭</button>
      </div>
    </header>
    {printError && <p className="alert" role="alert">{printError}</p>}
    <div className="document-preview__viewport" ref={viewport}>
      {page && paper && <div className="document-preview__frame" style={{ width: paper.width * scale, height: paper.height * scale }}>
        <PreviewPaper page={page} index={current} total={pages.length} scale={scale} />
      </div>}
    </div>
    <div className="document-preview__measure" aria-hidden="true" ref={measurement} />
  </dialog>;
}
