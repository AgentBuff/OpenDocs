import type { PDFDocumentProxy } from "pdfjs-dist";
import { api } from "../api.js";
import { recognizeWords, type OcrWord } from "../ocr/localImageOcr.js";

export type Scan = { words: OcrWord[]; width: number; height: number };

export async function scanPage(
  doc: PDFDocumentProxy, id: string, number: number, signal: AbortSignal, report: (message: string) => void,
): Promise<Scan> {
  const check = async () => {
    const access = await api.documentAccess(id);
    signal.throwIfAborted();
    if (access.enforcedWatermark || access.role === "viewer" && !access.security.allowCopy) {
      throw new Error("文件权限不允许识别文字。");
    }
    return access;
  };
  const before = await check();
  const page = await doc.getPage(number);
  signal.throwIfAborted();
  const initial = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: Math.min(2, 4096 / Math.max(initial.width, initial.height),
    Math.sqrt(8_000_000 / (initial.width * initial.height))) });
  const canvas = document.createElement("canvas");
  const width = canvas.width = Math.ceil(viewport.width);
  const height = canvas.height = Math.ceil(viewport.height);
  const task = page.render({ canvas, viewport });
  const stop = () => task.cancel();
  signal.addEventListener("abort", stop, { once: true });
  try {
    await task.promise;
    signal.throwIfAborted();
    const png = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, "image/png"));
    if (!png) throw new Error("无法读取扫描页。");
    const words = await recognizeWords(png, signal, report);
    const after = await check();
    if (after.role !== before.role || before.security.version !== after.security.version ||
        after.watermark !== before.watermark) throw new Error("文件权限已变化，请重新打开文件。");
    if (!words.length) throw new Error("未识别到文字，请尝试框选区域。");
    if (words.length > 10000) throw new Error("本页文字过多，请使用框选区域。");
    return { words, width, height };
  } finally {
    signal.removeEventListener("abort", stop);
    canvas.width = canvas.height = 0;
  }
}

// This transient text layer shares native PDF selection geometry. Only the
// confirmed quote and normalized annotation rectangles are submitted.
export function installScan(container: HTMLElement, scan: Scan) {
  const measure = document.createElement("canvas").getContext("2d");
  const scale = container.getBoundingClientRect().height / scan.height;
  if (!measure || !scale) return;
  const nodes = document.createDocumentFragment();
  for (const { text, bbox: { x0, y0, x1, y1 } } of scan.words) {
    if (!text || x0 < 0 || y0 < 0 || x1 > scan.width || y1 > scan.height || !(x0 < x1 && y0 < y1)) continue;
    const span = document.createElement("span");
    span.dataset.ocr = "word";
    const size = (y1 - y0) * scale;
    measure.font = size + "px sans-serif";
    const width = measure.measureText(text).width;
    if (!width) continue;
    span.style.left = (100 * x0 / scan.width) + "%";
    span.style.top = (100 * y0 / scan.height) + "%";
    span.style.font = measure.font;
    span.style.lineHeight = "1";
    span.style.transform = "scaleX(" + ((x1 - x0) * scale / width) + ")";
    span.textContent = text;
    if (nodes.childNodes.length) nodes.append(" ");
    nodes.append(span);
  }
  container.replaceChildren(nodes);
}
