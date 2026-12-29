// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { PreviewPage } from "../src/runtime/printPreviewPages.js";
import { buildPrintablePreview, PreviewPaper, usePreviewPrint } from "../src/runtime/printPreviewPages.js";

let root: Root;
let mount: HTMLElement;

function fixture(markup: string, count = 2): PreviewPage[] {
  const flow = document.createElement("div");
  flow.className = "document-preview__flow";
  flow.innerHTML = markup;
  document.body.append(flow);
  const section: PreviewPage["section"] = {
    sectionId: "s", rootBlockIds: [], pageNumbering: { startAt: 5, format: "upperRoman" },
    pageSetup: { width: 96, height: 95, marginLeft: 12, marginRight: 12, marginTop: 10, marginBottom: 10 },
    header: { default: { segments: [{ type: "pageCount" }] }, firstPage: { segments: [{ type: "pageNumber" }] },
      evenPages: { segments: [{ type: "text", content: { text: "偶", runs: [] } }, { type: "pageNumber" }] } },
    footer: { default: { segments: [{ type: "pageCount" }] }, firstPage: null, evenPages: null },
  };
  return Array.from({length: count}, (_, i) => ({ flow, section, start: i * 100, end:(i + 1) * 100, number: 5 + i, first: !i, format:"upperRoman" }));
}

beforeEach(() => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  vi.stubGlobal("requestAnimationFrame", (callback: FrameRequestCallback) => { queueMicrotask(() => callback(0)); return 1; });
  vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function(this: Element) {
    const [top, height] = (this.getAttribute("data-box") ?? "0:0").split(":").map(Number);
    return new DOMRect(10, 32 + top, 96, height);
  });
  mount = document.createElement("div");
  document.body.append(mount);
  root = createRoot(mount);
});

afterEach(() => {
  act(() => root.unmount());
  document.body.replaceChildren();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("printing the measured document preview", () => {
  it("prints identical page bands and section paper sizes with no off-page blocks in the body", () => {
    const pages = fixture('<p data-box="0:54">第一页</p><p data-box="105:62">第二页</p>');
    const other = fixture('<p data-box="0:20">下一节</p>', 1);
    other[0].section.pageSetup!.width = 144;
    const output = buildPrintablePreview([...pages, ...other]);
    const papers = output.querySelectorAll("article");
    expect(papers).toHaveLength(3);
    expect(papers[0].querySelector(".document-preview__slice")?.textContent).toBe("第一页");
    expect(papers[1].querySelector(".document-preview__slice")?.textContent).toBe("第二页");
    expect([...papers[0].querySelectorAll(".document-preview__band")].map(e=>e.textContent)).toEqual(["V", "3"]);
    expect([...papers[1].querySelectorAll(".document-preview__band")].map(e=>e.textContent)).toEqual(["偶VI", "3"]);
    expect(papers[0].style.page).toBe(papers[1].style.page);
    expect(papers[2].style.page).not.toBe(papers[0].style.page);
    expect(output.querySelector("style")?.textContent).toContain("size:144pt 95pt;margin:0");
    expect(papers[1].querySelector("p")?.style.top).toBe("5px");
    expect(papers[1].style.paddingLeft).toBe("16px");
  });

  it("bounds printed table DOM to the visible rows and keeps a crossing rowspan in both fragments", () => {
    const rows = Array.from({length: 20}, (_, i) =>
      `<tr data-box="${i * 20}:20"><td>row${i}</td>${i === 4 ? '<td rowspan="2" data-box="80:40">merged</td>' : ''}</tr>`).join("");
    const pages = fixture(`<table data-box="0:400"><colgroup><col><col></colgroup><tbody>${rows}</tbody></table>`, 4);
    const output = buildPrintablePreview(pages);
    const tables = output.querySelectorAll("table");
    expect([...tables].map(table=>table.rows.length)).toEqual([6, 6, 5, 5]);
    expect(tables[1].rows[0].textContent).toContain("merged");
    expect(tables[3].querySelector("col")?.style.width).toBe("96px");
    expect(tables[3].textContent).toContain("row19");
  });

  it("carries only the nearby wrapped lines of a long styled paragraph into each printed sheet", () => {
    const value = Array.from({length: 500}, (_, i) => String.fromCharCode(0x4e00 + i)).join("");
    const pages = fixture(`<p data-box="0:1000"><strong><em>${value}</em></strong></p>`, 10);
    // Ten glyphs per line, twenty pixels high. Both the source and the probe
    // begin at viewport Y=32. Clones are absolutely placed inside the probe.
    Object.defineProperty(Range.prototype, "getBoundingClientRect", { configurable: true, value(this: Range) {
      const el = this.startContainer.parentElement?.closest("p")!;
      const y = 32 + (parseFloat(el.style.top) || 0);
      const firstLine = Math.floor(this.startOffset / 10);
      const lastLine = Math.floor(Math.max(this.startOffset, this.endOffset - 1) / 10);
      return new DOMRect(10, y + firstLine * 20, 80, (lastLine - firstLine + 1) * 20);
    }});
    try {
      const output = buildPrintablePreview(pages);
      for (const [i, page] of [...output.querySelectorAll("article")].entries()) {
        const text = page.querySelector("strong em")!.textContent!;
        expect(text).toContain(value.slice(i * 50, (i + 1) * 50));
        expect(text.length).toBeLessThan(100);
      }
    } finally { Reflect.deleteProperty(Range.prototype, "getBoundingClientRect"); }
  });

  it("reuses the displayed flow on navigation and viewport zoom", () => {
    const pages = fixture('<p data-box="0:200">正文</p>');
    act(() => root.render(<PreviewPaper page={pages[0]} index={0} total={2} scale={1} />));
    const view = mount.querySelector(".document-preview__flow");
    act(() => root.render(<PreviewPaper page={pages[1]} index={1} total={2} scale={0.5} />));
    expect(mount.querySelector(".document-preview__flow")).toBe(view);
    expect(mount.querySelector("article")?.style.transform).toBe("scale(0.5)");
  });

  it("prepares only on demand, waits for image decoding, suppresses double clicks and cleans up after printing", async () => {
    const pages = fixture('<p data-box="0:40"><img src="/file">正文</p>', 1);
    let release!: () => void;
    const pending = new Promise<void>(resolve => { release = resolve; });
    const proto = HTMLImageElement.prototype;
    Object.defineProperty(proto, "decode", { configurable: true, value: () => pending });
    const native = vi.spyOn(window, "print").mockImplementation(() => { expect(document.querySelector(".document-preview-print article p")?.textContent).toBe("正文"); });
    let state!: ReturnType<typeof usePreviewPrint>;
    const measured = { current: pages };
    function Preview() { state = usePreviewPrint(measured); return null; }
    try {
      act(() => root.render(<Preview />));
      expect(document.querySelector(".document-preview-print")).toBeNull();
      let printing!: Promise<void>;
      act(() => { printing = state.print(); void state.print(); });
      expect(state.printing).toBe(true);
      expect(native).not.toHaveBeenCalled();
      await act(async () => { release(); await printing; });
      expect(native).toHaveBeenCalledTimes(1);
      expect(state.printing).toBe(false);
      window.dispatchEvent(new Event("afterprint"));
      expect(document.querySelector(".document-preview-print")).toBeNull();
    } finally {
      Reflect.deleteProperty(proto, "decode");
    }
  });

  it("uses a replaced measurement flow while preparing the first print without waiting for another render", async () => {
    const initial = fixture('<p data-box="0:35"><img src="/delayed">旧内容</p>', 1);
    const measured = { current: initial };
    let release!: () => void;
    const ready = new Promise<void>(resolve => { release = resolve; });
    Object.defineProperty(initial[0].flow.querySelector("img")!, "decode", { value: () => ready });
    const native = vi.spyOn(window, "print").mockImplementation(() => {});
    let state!: ReturnType<typeof usePreviewPrint>;
    function Preview() { state = usePreviewPrint(measured); return null; }
    act(() => root.render(<Preview />));
    await act(async () => {
      const printing = state.print();
      initial[0].flow.remove();
      measured.current = fixture('<p data-box="0:35">更新后的正文</p>', 1);
      release();
      await printing;
    });
    expect(native).toHaveBeenCalledTimes(1);
    expect(document.querySelector(".document-preview-print article p")?.textContent).toBe("更新后的正文");
    expect(state.printError).toBe("");
  });

  it("reports a failed asset and avoids sending an empty page to the print dialog", async () => {
    const pages = fixture('<p data-box="0:75"><img src="/missing"></p>', 1);
    const image = pages[0].flow.querySelector("img")!;
    Object.defineProperty(image, "decode", { value: () => Promise.reject(new Error("unavailable")) });
    let state!: ReturnType<typeof usePreviewPrint>;
    const measured = { current: pages };
    function Preview() { state = usePreviewPrint(measured); return null; }
    const native = vi.spyOn(window, "print").mockImplementation(() => {});
    act(() => root.render(<Preview />));
    await act(async () => { await state.print(); });
    expect(native).not.toHaveBeenCalled();
    expect(state.printError).toContain("打印准备失败");
    expect(document.querySelector(".document-preview-print")).toBeNull();
    expect(() => buildPrintablePreview(fixture("", 1))).toThrow("无法测量");
  });
});
