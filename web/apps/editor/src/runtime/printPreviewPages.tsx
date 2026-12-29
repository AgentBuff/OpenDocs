import { projectedConnections, snapshotConnections } from "../blocks/shapes/connectionLayer.js";
import { watermarkBackground } from "./pageAppearance.js";
import { useCallback, useLayoutEffect, useRef, useState } from "react";
import type { DocumentPrintSection } from "@open-office/document-engine";
import { formatPreviewPageNumber, resolveBand } from "./sectionBands.js";
export { formatPreviewPageNumber } from "./sectionBands.js";
import type { PageNumberFormat } from "@open-office/schema/artifact";
import { richTextToDom } from "../blocks/richText.js";
import { DEFAULT_PAGE_SETUP } from "../chrome/PageSetupPanel.js";
import "../chrome/print-preview-pages.css";

export interface PreviewPage {
  flow: HTMLElement;
  /** Exact content for a multi-column sheet, measured at the final column widths. */
  columnBody?: HTMLElement;
  section: DocumentPrintSection;
  start: number;
  end: number;
  number: number;
  first: boolean;
  format: PageNumberFormat;
}

export function paperMetrics(section: DocumentPrintSection) {
  const setup = section.pageSetup ?? DEFAULT_PAGE_SETUP;
  const px = 96 / 72;
  return {
    width: setup.width * px, height: setup.height * px,
    top: setup.marginTop * px, left: setup.marginLeft * px, bottom: setup.marginBottom * px,
    bodyWidth: (setup.width - setup.marginLeft - setup.marginRight) * px,
    bodyHeight: (setup.height - setup.marginTop - setup.marginBottom) * px,
  };
}

function makePaper(page: PreviewPage, index: number, total: number, body: HTMLElement, scale = 1) {
  const paper = paperMetrics(page.section);
  const sheet = document.createElement("article");
  sheet.className = "document-preview__paper";
  sheet.setAttribute("aria-label", `第 ${index + 1} 页`);
  Object.assign(sheet.style, {
    width: `${paper.width}px`, height: `${paper.height}px`, transform: `scale(${scale})`,
    paddingLeft: `${paper.left}px`, paddingTop: `${paper.top}px`,
  });
  const appearance = page.section.appearance;
  if (appearance) {
    sheet.style.backgroundColor = appearance.shading;
    if (appearance.shading.toUpperCase() === "#1E2430") sheet.style.color = "#E5E7EB";
    if (appearance.watermark) {
      sheet.style.backgroundImage = watermarkBackground(appearance.watermark);
      sheet.dataset.watermarkText = appearance.watermark.text;
    }
  }
  const slice = document.createElement("div");
  slice.className = "document-preview__slice";
  slice.style.width = `${paper.bodyWidth}px`;
  slice.style.height = `${page.end - page.start}px`;
  slice.append(body);
  sheet.append(slice);
  const number = formatPreviewPageNumber(page.number, page.format);
  for (const kind of ["header", "footer"] as const) {
    const variants = page.section[kind];
    if (!variants) continue;
    const band = document.createElement("div");
    band.className = "document-preview__band";
    Object.assign(band.style, {
      left: `${paper.left}px`, width: `${paper.bodyWidth}px`,
      [kind === "header" ? "top" : "bottom"]: "0",
      height: `${kind === "header" ? paper.top : paper.bottom}px`,
    });
    for (const segment of resolveBand(page.section, variants, page.first, page.number).segments) {
      if (segment.type === "text") band.append(richTextToDom(segment.content));
      else band.append(segment.type === "pageNumber" ? number : String(total));
    }
    for (const link of band.querySelectorAll("a")) link.removeAttribute("href");
    sheet.append(band);
  }
  return sheet;
}

// The number slot is reserved before layout. Resolve destinations from the
// actual fragments after pagination, including sections with restarted numbers.
export function resolveTocPages(pages: readonly PreviewPage[]) {
  const groups = new Map<HTMLElement, PreviewPage[]>();
  const offsets = new Map<HTMLElement, number>();
  for (const [i, page] of pages.entries()) {
    const body = page.columnBody ?? page.flow;
    if (!groups.has(body)) { groups.set(body, []); offsets.set(body, i); }
    groups.get(body)!.push(page);
  }
  const entries = [...groups.keys()].flatMap(body => Array.from(body.querySelectorAll<HTMLElement>("[data-toc-target]")));
  if (!entries.length) return;
  const destinations = new Map<string, number>();
  for (const [body, group] of groups) {
    const origin = body.getBoundingClientRect().top;
    for (const heading of body.querySelectorAll<HTMLElement>('[data-outline-level][data-block-id]')) {
      const id = heading.dataset.blockId!;
      if (destinations.has(id)) continue;
      const local = group.length === 1 ? 0 : firstIntersectingPage(group, heading.getBoundingClientRect().top - origin);
      if (local < group.length) destinations.set(id, offsets.get(body)! + local);
    }
  }
  for (const link of entries) {
    const index = destinations.get(link.dataset.tocTarget!);
    const number = link.querySelector<HTMLElement>("[data-toc-number]");
    if (index === undefined) {
      delete link.dataset.tocPage;
      if (number) number.textContent = "–";
      continue;
    }
    link.dataset.tocPage = String(index);
    if (number) number.textContent = formatPreviewPageNumber(pages[index].number, pages[index].format);
  }
}

export function PreviewPaper({ page, index, total, scale }: { page: PreviewPage; index: number; total: number; scale: number }) {
  const host = useRef<HTMLDivElement>(null);
  const cached = useRef<{ flow: HTMLElement; translated: HTMLElement } | null>(null);
  useLayoutEffect(() => {
    const flow = page.columnBody ?? page.flow;
    if (cached.current?.flow !== flow || flow.querySelector("[data-toc-target]")) {
      const translated = document.createElement("div");
      translated.append(flow.cloneNode(true));
      cached.current = { flow, translated };
    }
    const translated = cached.current.translated;
    translated.style.transform = `translateY(-${page.start}px)`;
    const paper = makePaper(page, index, total, translated, scale);
    host.current?.replaceChildren(paper);
    const slice = paper.querySelector(".document-preview__slice")!.getBoundingClientRect();
    for (const link of paper.querySelectorAll<HTMLElement>("[data-toc-page]")) {
      const rect = link.getBoundingClientRect();
      const visible = rect.bottom > slice.top && rect.top < slice.bottom;
      link.tabIndex = visible ? 0 : -1;
      link.setAttribute("role", "link");
      link.setAttribute("aria-hidden", String(!visible));
    }
    return projectedConnections(translated);
  }, [page, index, total, scale]);
  return <div ref={host} />;
}

interface PositionedBlock {
  element: HTMLElement;
  left: number;
  top: number;
  bottom: number;
  width: number;
}

/** Index leaf blocks once. Column/group containers supply the measured coordinates. */
function positionBlocks(flow: HTMLElement) {
  const origin = flow.getBoundingClientRect();
  const blocks: PositionedBlock[] = [];
  const visit = (node: HTMLElement) => {
    if (["page", "columns", "column"].includes(node.dataset.blockKind ?? "")) {
      Array.from(node.children).forEach(child => visit(child as HTMLElement));
      return;
    }
    const rect = node.getBoundingClientRect();
    if (rect.height > 0) blocks.push({
      element: node, left: rect.left - origin.left, top: rect.top - origin.top,
      bottom: rect.bottom - origin.top, width: rect.width,
    });
  };
  Array.from(flow.children).forEach(child => visit(child as HTMLElement));
  return blocks;
}

function firstIntersectingPage(pages: readonly PreviewPage[], offset: number) {
  let start = 0;
  let end = pages.length;
  while (start < end) {
    const mid = Math.floor((start + end) / 2);
    if (pages[mid].end <= offset) start = mid + 1;
    else end = mid;
  }
  return start;
}

function positionedClone(element: HTMLElement, box: PositionedBlock, page: PreviewPage) {
  Object.assign(element.style, {
    position: "absolute", margin: "0", top: `${box.top - page.start}px`, left: `${box.left}px`,
    boxSizing: "border-box", width: `${box.width}px`, breakBefore: "auto", breakInside: "auto",
  });
  return element;
}

/**
 * Trim a tall text block to this sheet's original wrapped lines, keeping a line
 * of context on either side. Align a shared glyph against the measured DOM so
 * inline font sizes, baseline shifts and paragraph padding survive the trim.
 */
function textSlices(box: PositionedBlock, probe: HTMLElement) {
  const source = box.element;
  const doc = source.ownerDocument;
  const top = source.getBoundingClientRect().top - box.top;
  const range = doc.createRange();
  const bleed = Math.max(32, parseFloat(getComputedStyle(source).lineHeight) * 2 || 32);
  const texts = doc.createTreeWalker(source, NodeFilter.SHOW_TEXT);
  const runs: { node: Text; top: number; bottom: number }[] = [];
  for (let node = texts.nextNode() as Text | null; node; node = texts.nextNode() as Text | null) {
    if (!node.length) continue;
    range.selectNodeContents(node);
    const bounds = range.getBoundingClientRect();
    runs.push({ node, top: bounds.top, bottom: bounds.bottom });
  }
  let firstRun = 0;
  return (page: PreviewPage) => {
    const firstY = top + page.start - bleed;
    const lastY = top + page.end + bleed;
    let first: { text: Text; offset: number } | null = null;
    let last: { text: Text; offset: number } | null = null;
    const pointAtHeight = (text: Text, y: number) => {
      let low = 0;
      let high = text.length;
      while (low < high) {
        const middle = Math.floor((low + high) / 2);
        range.setStart(text, middle);
        range.setEnd(text, middle + 1);
        if (range.getBoundingClientRect().bottom <= y) low = middle + 1;
        else high = middle;
      }
      return low;
    };
    while (firstRun < runs.length && runs[firstRun].bottom <= firstY) firstRun++;
    for (let i = firstRun; i < runs.length; i++) {
      const rect = runs[i];
      const node = rect.node;
      if (rect.top > lastY + bleed) break;
      if (rect.bottom <= firstY || rect.top >= lastY) continue;
      const offset: number = first || rect.top >= firstY ? 0 : pointAtHeight(node, firstY);
      const end = rect.bottom <= lastY ? node.length : pointAtHeight(node, lastY);
      if (end <= offset) continue;
      first ??= { text: node, offset };
      last = { text: node, offset: end };
    }
    if (!first || !last) return null;
    range.setStart(first.text, first.offset);
    range.setEnd(last.text, last.offset);
    let content: Node = range.cloneContents();
    let ancestor = range.commonAncestorContainer;
    if (ancestor.nodeType === Node.TEXT_NODE) ancestor = ancestor.parentElement!;
    // Range.cloneContents omits the common ancestor and its styles.
    while (ancestor !== source) {
      const wrapper = ancestor.cloneNode(false) as HTMLElement;
      wrapper.append(content);
      content = wrapper;
      ancestor = ancestor.parentElement!;
    }
    const copy = positionedClone(source.cloneNode(false) as HTMLElement, box, page);
    copy.append(content);
    if (page.start - bleed > box.top) copy.style.textIndent = "0";
    const walker = doc.createTreeWalker(copy, NodeFilter.SHOW_TEXT);
    let firstCopy = walker.nextNode() as Text | null;
    while (firstCopy && !firstCopy.length) firstCopy = walker.nextNode() as Text | null;
    if (!firstCopy) return null;
    range.setEnd(first.text, first.offset + 1);
    const originalGlyph = range.getBoundingClientRect().top - top - page.start;
    probe.append(copy);
    range.setStart(firstCopy, 0);
    range.setEnd(firstCopy, 1);
    const copiedGlyph = range.getBoundingClientRect().top - probe.getBoundingClientRect().top;
    copy.style.top = `${box.top - page.start + originalGlyph - copiedGlyph}px`;
    copy.remove();
    return copy;
  };
}

/** Keep the original column geometry and the row that owns a merged cell crossing the slice. */
function tableSlices(table: HTMLTableElement, box: PositionedBlock) {
  const rows = Array.from(table.rows);
  if (!rows.length) return null;
  const offset = table.getBoundingClientRect().top - box.top;
  const boxes = rows.map(row => {
    const rect = row.getBoundingClientRect();
    return { top: rect.top - offset, bottom: rect.bottom - offset };
  });
  const owners = rows.map((_, index) => index);
  for (const [i, row] of rows.entries()) {
    for (const cell of Array.from(row.cells)) {
      const afterSpan = cell.rowSpan === 0 ? rows.length : Math.min(rows.length, i + cell.rowSpan);
      for (let j = i + 1; j < afterSpan; j++) owners[j] = Math.min(owners[j], i);
    }
  }
  const columns = table.querySelector("colgroup")?.cloneNode(true) as HTMLElement | undefined;
  if (columns) {
    const source = table.querySelectorAll("colgroup col");
    columns.querySelectorAll("col").forEach((col, index) => {
      const width = source[index]?.getBoundingClientRect().width;
      if (width) col.style.width = `${width}px`;
    });
  }
  let first = 0;
  return (page: PreviewPage) => {
    while (first + 1 < rows.length && boxes[first].bottom <= page.start) first++;
    let from = first;
    while (owners[from] < from) from = owners[from];
    let to = first + 1;
    while (to < rows.length && boxes[to].top < page.end) to++;
    const copy = table.cloneNode(false) as HTMLTableElement;
    if (columns) {
      copy.append(columns.cloneNode(true));
      copy.style.tableLayout = "fixed";
    }
    const tbody = copy.createTBody();
    let bottom = -Infinity;
    for (let i = from; i < to; i++) {
      const row = rows[i].cloneNode(true) as HTMLTableRowElement;
      row.style.height = `${boxes[i].bottom - boxes[i].top}px`;
      for (const cell of Array.from(row.cells)) {
        // Spans going beyond this printed fragment still need their physical
        // height for bottom/middle alignment of the original cell's content.
        if (cell.rowSpan > 1 || cell.rowSpan === 0) {
          const original = rows[i].cells[cell.cellIndex];
          const rect = original.getBoundingClientRect();
          if (rect.bottom - offset > boxes[to - 1].bottom) bottom = Math.max(bottom, rect.bottom - offset);
        }
      }
      tbody.append(row);
    }
    // Include trailing rows belonging to a continuing merged cell; the page
    // viewport clips them while retaining the cell's actual vertical alignment.
    for (let i = to; i < rows.length && boxes[i].top < bottom; i++) tbody.append(rows[i].cloneNode(true));
    const top = box.top + boxes[from].top - boxes[0].top;
    return positionedClone(copy, { ...box, top }, page);
  };
}

function blockSlices(box: PositionedBlock, first: PreviewPage, probe: HTMLElement) {
  if (box.bottom - box.top <= paperMetrics(first.section).bodyHeight) return null;
  if (box.element instanceof HTMLTableElement) return tableSlices(box.element, box);
  if (box.element.matches("p, pre, blockquote, h1, h2, h3, h4, h5, h6") &&
    !box.element.querySelector("img") && typeof Range.prototype.getBoundingClientRect === "function") {
    return textSlices(box, probe);
  }
  return null;
}

export function buildPrintablePreview(pages: readonly PreviewPage[]) {
  const output = document.createElement("div");
  output.className = "document-preview-print";
  output.id = "document-preview-print";
  const styles = document.createElement("style");
  const sections = new Map<HTMLElement, PreviewPage[]>();
  for (const page of pages) {
    const group = sections.get(page.flow) ?? [];
    group.push(page);
    sections.set(page.flow, group);
  }
  let index = 0;
  for (const [flow, sectionPages] of sections) {
    const pageName = `ooPreviewSection${index}`;
    const setup = sectionPages[0].section.pageSetup ?? DEFAULT_PAGE_SETUP;
    styles.append(`@page ${pageName}{size:${setup.width}pt ${setup.height}pt;margin:0}\n`);
    if (sectionPages[0].columnBody) {
      const fontFamily = getComputedStyle(flow).fontFamily;
      for (const page of sectionPages) {
        const body = page.columnBody!.cloneNode(true) as HTMLElement;
        body.style.fontFamily = fontFamily;
        if (body.querySelector("[data-frame-edges]") && flow.parentElement) {
          flow.parentElement.append(body);
          try {
            const links = snapshotConnections(body);
            if (links) body.append(links);
          } finally { body.remove(); }
        }
        const paper = makePaper(page, index++, pages.length, body);
        paper.style.page = pageName;
        output.append(paper);
      }
      continue;
    }
    const bodies = sectionPages.map(() => {
      const body = flow.cloneNode(false) as HTMLElement;
      body.style.position = "relative";
      body.style.fontFamily = getComputedStyle(flow).fontFamily;
      return body;
    });
    const probe = flow.cloneNode(false) as HTMLElement;
    Object.assign(probe.style, { position: "absolute", visibility: "hidden", top: "0", left: "0" });
    flow.parentElement?.append(probe);
    try {
      const blocks = positionBlocks(flow);
      if (!blocks.length && sectionPages.some(page => page.end > page.start)) {
        throw new Error("无法测量当前页面的正文");
      }
      for (const box of blocks) {
        const fragment = blockSlices(box, sectionPages[0], probe);
        for (let i = firstIntersectingPage(sectionPages, box.top); i < sectionPages.length && sectionPages[i].start < box.bottom; i++) {
          const page = sectionPages[i];
          bodies[i].append(fragment?.(page) ?? positionedClone(box.element.cloneNode(true) as HTMLElement, box, page));
        }
      }
    } finally {
      probe.remove();
    }
    const links = snapshotConnections(flow);
    for (const [i, page] of sectionPages.entries()) {
      if (links) {
        const overlay = links.cloneNode(true) as SVGSVGElement;
        overlay.style.top = -page.start+"px";
        bodies[i].append(overlay);
      }
      const paper = makePaper(page, index++, pages.length, bodies[i]);
      paper.style.page = pageName;
      output.append(paper);
    }
  }
  const anchored = new Set<string>();
  for (const heading of output.querySelectorAll<HTMLElement>('[data-outline-level][data-block-id]')) {
    const id = heading.dataset.blockId!;
    if (!anchored.has(id)) heading.id = "toc-heading-" + id;
    anchored.add(id);
  }
  // The measurement flow strips all links. Only synthesize internal destinations
  // for headings actually present on the printed sheets.
  for (const link of output.querySelectorAll<HTMLAnchorElement>("a[data-toc-target]")) {
    const id = link.dataset.tocTarget!;
    if (anchored.has(id)) link.href = "#toc-heading-" + encodeURIComponent(id);
  }
  output.prepend(styles);
  return output;
}

export function usePreviewPrint(pagesRef: { readonly current: readonly PreviewPage[] }) {
  const active = useRef(false);
  const life = useRef(0);
  const [printing, setPrinting] = useState(false);
  const [printError, setPrintError] = useState("");
  const output = useRef<HTMLElement | null>(null);
  useLayoutEffect(() => {
    life.current++;
    const cleanup = () => {
      output.current?.remove();
      output.current = null;
    };
    // File > Print can deliver beforeprint before (or after) switching media.
    // Only use the preview surface when its real screen geometry is available.
    const prepareNative = () => {
      const latest = pagesRef.current;
      if (output.current || !latest.length || latest.some(page => !page.flow.getBoundingClientRect().width)) return;
      if (!window.matchMedia?.("print").matches) {
        output.current = buildPrintablePreview(latest);
        document.body.append(output.current);
      }
    };
    window.addEventListener("beforeprint", prepareNative);
    window.addEventListener("afterprint", cleanup);
    return () => {
      life.current++;
      active.current = false;
      window.removeEventListener("beforeprint", prepareNative);
      window.removeEventListener("afterprint", cleanup);
      cleanup();
    };
  }, [pagesRef]);
  const print = useCallback(async (ofd?: { id: string; title: string }) => {
    if (active.current || !pagesRef.current.length) return;
    const current = life.current;
    active.current = true;
    setPrinting(true);
    setPrintError("");
    try {
      let before: readonly PreviewPage[];
      do {
        before = pagesRef.current;
        const unique = new Map<string, HTMLImageElement>();
        for (const flow of new Set(before.map(page => page.flow))) {
          for (const image of flow.querySelectorAll("img")) unique.set(image.currentSrc || image.src, image);
        }
        await Promise.all([document.fonts?.ready, ...[...unique.values()].map(image => image.decode())]);
        // Image loads and font events schedule a new measurement in rAF.
        await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
      } while (life.current === current && pagesRef.current !== before && pagesRef.current.length);
      if (life.current === current && pagesRef.current.length) {
        const printable = buildPrintablePreview(pagesRef.current);
        if (ofd) {
          // Measure the unscaled print projection outside the viewport.
          printable.removeAttribute("id");
          printable.className = "document-ofd-measure";
          printable.inert = true;
          Object.assign(printable.style, { display: "block", position: "fixed", left: "-30000px", top: "0", pointerEvents: "none" });
        }
        output.current?.remove();
        output.current = printable;
        document.body.append(printable);
        await Promise.all([document.fonts?.ready, ...Array.from(printable.querySelectorAll("img"), image => image.decode())]);
        if (life.current !== current) return;
        if (ofd) {
          const { downloadOfd } = await import("./documentOfd.js");
          if (life.current === current) await downloadOfd(printable, ofd.id, ofd.title);
          printable.remove();
          if (output.current === printable) output.current = null;
        } else window.print();
      }
    } catch (error) {
      if (life.current === current) {
        output.current?.remove();
        output.current = null;
        setPrintError(ofd && error instanceof Error ? "OFD 导出失败，请检查页面。" + error.message : "打印准备失败，请检查页面和图片后重试。");
      }
    } finally {
      if (life.current === current) { active.current = false; setPrinting(false); }
    }
  }, [pagesRef]);
  return { print, printing, printError };
}
