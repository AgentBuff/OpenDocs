import { OPS, PermissionFlag, Util, type PDFDocumentProxy, type PDFPageProxy } from "pdfjs-dist";
import { recognizeImageText } from "../ocr/localImageOcr.js";
import { groupLines, type Fragment, type PdfPageOutput, type OfficeFormat } from "./officeLayout.js";
import { pdfRules } from "./pdfRules.js";
import { ruledTable } from "./ruledTable.js";
import { pageBudget } from "./pdfTools.js";

const paintsText = new Set([
  OPS.showText,
  OPS.showSpacedText,
  OPS.nextLineShowText,
  OPS.nextLineSetSpacingShowText,
]);
async function extract(page: PDFPageProxy, signal: AbortSignal, format: OfficeFormat) {
  let view = page.getViewport({ scale: 1 });
  const fragments: Fragment[] = [];
  const content = await page.getTextContent();
  signal.throwIfAborted();
  if (content.items.length > 50000) throw new Error("单页文字过多，请选择其他页。");
  // Normalize a dominant quarter-turn before grouping baselines. A rotated
  // annotation on an otherwise upright sheet must not turn the entire page.
  {
    const votes = [0,0,0,0];
    let total = 0;
    for (const item of content.items) {
      if (!("str" in item) || !item.str.trim()) continue;
      const m = Util.transform(view.transform, item.transform);
      const quarter = Math.atan2(m[1], m[0]) * 2 / Math.PI;
      total += item.str.length;
      const direction = (Math.round(quarter) + 4) % 4;
      if (Math.abs(quarter - Math.round(quarter)) < 0.02) votes[direction]! += item.str.length;
    }
    const turn = votes.findIndex(count => count > total * 0.8);
    if (turn > 0) view = page.getViewport({scale: 1, rotation: (page.rotate - turn * 90 + 360) % 360});
  }
  // Match spans to glyphs conservatively. When spacing or ligatures prevent
  // matching, use a neutral color instead of borrowing a different span's style.
  const ops = await page.getOperatorList();
  const spans: { text: string; color: string }[] = [];
  let color = "000000";
  const stack: string[] = [];
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i],
      args = ops.argsArray[i];
    if (fn === OPS.save) stack.push(color);
    else if (fn === OPS.restore) color = stack.pop() ?? "000000";
    else if (fn === OPS.setFillRGBColor && typeof args?.[0] === "string" && /^#[\da-f]{6}$/i.test(args[0]))
      color = args[0].slice(1);
    else if (fn === OPS.setFillGray) color = "000000";
    else if (fn === OPS.showText && Array.isArray(args?.[0])) {
      const text = args[0]
        .map((g: { unicode?: string }) => g?.unicode ?? "")
        .join("")
        .replace(/\s/g, "");
      if (text) spans.push({ text, color });
    }
  }
  let index = 0;
  for (const item of content.items) {
    if (!("str" in item) || !item.str.trim()) continue;
    const m = Util.transform(view.transform, item.transform);
    const x = m[4]!,
      y = m[5]!,
      size = Math.hypot(m[2]!, m[3]!);
    if (
      !Number.isFinite(size + x + y + item.width) ||
      size <= 0 ||
      y < 0 ||
      x >= view.width ||
      y > view.height + size ||
      x + item.width < 0
    )
      continue;
    const font = page.commonObjs.has(item.fontName) ? page.commonObjs.get(item.fontName) : undefined;
    const plain = item.str.replace(/\s/g, "");
    const span = spans[index];
    const match = span?.text === plain;
    if (match) index++;
    else if (span?.text.startsWith(plain)) span.text = span.text.slice(plain.length);
    else if (span) index++;
    const quarter = Math.atan2(m[1]!, m[0]!) * 2 / Math.PI;
    const turn = (Math.round(quarter) + 4) % 4;
    fragments.push({
      ...(Math.abs(quarter - Math.round(quarter)) < 0.02 && (turn === 1 || turn === 2 || turn === 3) ? { turn } : {}),
      text: item.str,
      x: Math.max(0, x),
      y,
      size: Math.min(size, 400),
      width: item.width * view.scale,
      color: match ? span.color : "000000",
      bold: !!font?.bold || /bold/i.test(font?.name ?? ""),
      italic: !!font?.italic,
    });
  }
  const table = format !== "pptx" ? ruledTable(pdfRules(ops, view.transform), fragments) : undefined;
  return { lines: groupLines(fragments), table, view };
}
async function raster(page: PDFPageProxy, signal: AbortSignal, withoutText: boolean, rotation: number) {
  const view = page.getViewport({ scale: 2, rotation });
  const w = Math.ceil(view.width),
    h = Math.ceil(view.height);
  pageBudget(w, h);
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const job = page.render({
    canvas,
    viewport: view,
    background: "white",
    operationsFilter: withoutText ? (index, list) => !paintsText.has(list.fnArray[index]!) : undefined,
  });
  const stop = () => job.cancel();
  signal.addEventListener("abort", stop, { once: true });
  try {
    await job.promise;
    signal.throwIfAborted();
    return await new Promise<Blob>((resolve, reject) =>
      canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("页面图像生成失败"))), "image/png"),
    );
  } finally {
    signal.removeEventListener("abort", stop);
    canvas.width = canvas.height = 0;
  }
}
export async function readOfficePages(
  doc: PDFDocumentProxy,
  numbers: number[],
  format: OfficeFormat,
  mode: "edit" | "image",
  ocr: boolean,
  signal: AbortSignal,
  status: (s: string) => void,
  checkAccess: () => Promise<void>,
) {
  const permissions = await doc.getPermissions();
  if (permissions && !permissions.has(PermissionFlag.COPY)) throw new Error("此 PDF 不允许复制内容。");
  if (!numbers.length) throw new Error("请至少选择一页。");
  let bytes = 0,
    chars = 0,
    items = 0;
  const pages: PdfPageOutput[] = [];
  for (const [i, n] of numbers.entries()) {
    signal.throwIfAborted();
    const prefix = `正在转换 ${i + 1} / ${numbers.length} · 第 ${n} 页`;
    status(prefix);
    if (i && i % 25 === 0) {
      await checkAccess();
      signal.throwIfAborted();
    }
    const page = await doc.getPage(n);
    try {
      signal.throwIfAborted();
      const image = mode === "image" && format !== "xlsx";
      const { lines, table, view } = image
        ? { lines: [], table: undefined, view: page.getViewport({ scale: 1 }) }
        : await extract(page, signal, format);
      const { width, height } = view;
      if (!Number.isFinite(width + height) || height < 1 || width < 1) throw new Error("页面尺寸无效。");
      pageBudget(Math.ceil(width), Math.ceil(height));
      const result: PdfPageOutput = { number: n, width, height, lines, table };
      if (format !== "xlsx" || !lines.length) {
        signal.throwIfAborted();
        const hasText = lines.length > 0;
        const blob = await raster(page, signal, hasText, view.rotation);
        if (!image && !lines.length && ocr) {
          const text = await recognizeImageText(blob, signal, (s) => status(prefix + " · " + s), true);
          const rows = text.split(/\r?\n/).filter((s) => s.trim());
          const size = Math.min(14, (height * 0.85) / (rows.length + 1));
          rows.forEach((line, k) => {
            const cells = line.trim().split(/\t+| {2,}/);
            const step = (width * 0.9) / cells.length;
            lines.push(
              cells.map((text, col) => ({
                text,
                x: width * 0.05 + step * col,
                y: height * 0.06 + size * (k + 1),
                width: step * 0.95,
                size,
              })),
            );
          });
        }
        // A blank, image-only page must keep its place even when OCR finds nothing.
        if (hasText || !lines.length) {
          bytes += blob.size;
          if (bytes > 100 * 1024 * 1024) throw new Error("图像超过 100 MB，请分批转换。");
          result.background = new Uint8Array(await blob.arrayBuffer());
        }
      }
      for (const row of lines)
        for (const item of row) {
          chars += item.text.length;
          if (++items > 150000 || chars > 3000000) throw new Error("转换内容过多，请分批处理。");
        }
      pages.push(result);
    } finally {
      // Release PDF.js operator lists and decoded images between pages.
      page.cleanup();
    }
  }
  signal.throwIfAborted();
  return pages;
}
