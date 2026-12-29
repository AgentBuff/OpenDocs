import { startFileDownload } from "../interaction/fileDownload.js";
import { useEffect, useRef, useState } from "react";
import { QRCodeCanvas } from "qrcode.react";
import { zipSync } from "fflate";
import type { PDFDocumentProxy } from "pdfjs-dist";
import type { PdfSelection } from "@open-office/schema/api";
import { api } from "../api.js";
import { drawMark, pageBudget, rangePages } from "./pdfTools.js";

type Options = {
  id: string;
  title: string;
  doc: PDFDocumentProxy;
  current: number;
  marks: PdfSelection[];
  close: () => void;
};
export function PdfImageExport({ id, title, doc, current, marks, close }: Options) {
  const dialog = useRef<HTMLDialogElement>(null);
  const qr = useRef<HTMLCanvasElement>(null);
  const active = useRef(false);
  const [selection, setSelection] = useState("current");
  const [custom, setCustom] = useState(String(current));
  const [scale, setScale] = useState(2);
  const [theme, setTheme] = useState("normal");
  const [format, setFormat] = useState("png");
  const [code, setCode] = useState(false);
  const [stamp, setStamp] = useState("");
  const [annotated, setAnnotated] = useState(true);
  const [status, setStatus] = useState("");
  const [busy, setBusy] = useState(false);
  const link = new URL("/", location.href);
  link.searchParams.set("doc", id);
  link.searchParams.set("shared", "1");
  useEffect(() => {
    dialog.current?.showModal();
    return () => {
      active.current = false;
    };
  }, []);
  async function check() {
    const access = await api.documentAccess(id);
    if (access.role === "viewer" && !access.security.allowCopy) throw new Error("文件已禁止复制或导出");
    return access.watermark;
  }
  async function run() {
    if (active.current) return;
    active.current = true;
    setBusy(true);
    try {
      const pages = rangePages(
        selection === "current" ? String(current) : selection === "all" ? "1-" + doc.numPages : custom,
        doc.numPages,
      );
      if (pages.length > 100) throw new Error("每批最多转换 100 页，请分批导出");
      const required = await check();
      const files: Record<string, Uint8Array> = {};
      let bytes = 0;
      for (const [index, n] of pages.entries()) {
        if (!active.current) return;
        setStatus("正在转换 " + (index + 1) + " / " + pages.length);
        const page = await doc.getPage(n);
        const view = page.getViewport({ scale });
        const w = Math.ceil(view.width),
          h = Math.ceil(view.height);
        pageBudget(w, h);
        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d")!;
        await page.render({ canvas, viewport: view, background: "white" }).promise;
        if (theme !== "normal") {
          ctx.filter = theme === "night" ? "invert(92%) hue-rotate(180deg)" : "grayscale(100%)";
          ctx.drawImage(canvas, 0, 0);
          ctx.filter = "none";
        }
        if (annotated) for (const mark of marks) if (mark.page === n) drawMark(ctx, mark, w, h);
        const text = [required, stamp.trim()].filter(Boolean).join(" · ");
        if (text) {
          ctx.save();
          ctx.translate(w / 2, h / 2);
          ctx.rotate(-Math.PI / 7);
          ctx.font = "bold " + Math.max(12, Math.round(Math.min(w, h) / 24)) + "px sans-serif";
          ctx.textAlign = "center";
          ctx.fillStyle = theme === "night" ? "#ffffff66" : "#37415142";
          const span = Math.hypot(w, h);
          for (let y = -span; y <= span; y += Math.max(40, h / 4)) ctx.fillText(text, 0, y, w * 0.8);
          ctx.restore();
        }
        if (code && qr.current) {
          const side = Math.floor(Math.min(w, h) * 0.18);
          if (side < 90) throw new Error("二维码空间不足，请提高清晰度");
          ctx.imageSmoothingEnabled = false;
          ctx.drawImage(qr.current, w - side - 10, h - side - 10, side, side);
        }
        const blob = await new Promise<Blob>((resolve, reject) =>
          canvas.toBlob((b) => (b ? resolve(b) : reject(new Error("图像编码失败"))), "image/" + format, 0.95),
        );
        canvas.width = canvas.height = 1;
        bytes += blob.size;
        if (bytes > 128 * 1024 * 1024) throw new Error("图片合计超过 128 MB，请分批导出");
        files["page-" + String(n).padStart(4, "0") + "." + (format === "jpeg" ? "jpg" : "png")] = new Uint8Array(
          await blob.arrayBuffer(),
        );
      }
      if ((await check()) !== required) throw new Error("文件设置已更新，请重新导出");
      if (!active.current) return;
      const file = Object.keys(files)[0]!;
      const multi = pages.length > 1;
      const result = new Blob([new Uint8Array(multi ? zipSync(files, { level: 0 }) : files[file]!)], {
        type: multi ? "application/zip" : "image/" + format,
      });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(result);
      a.download = title + (multi ? "-图片.zip" : "-" + file);
      startFileDownload(a);
      setTimeout(() => URL.revokeObjectURL(a.href), 30000);
      close();
    } catch (err) {
      setStatus(err instanceof Error ? err.message : "转换失败");
    } finally {
      active.current = false;
      setBusy(false);
    }
  }
  return (
    <dialog className="pdf-dialog" aria-label="PDF 转图片" ref={dialog} onCancel={close}>
      <form
        onSubmit={(e) => {
          e.preventDefault();
          void run();
        }}
      >
        <h2>PDF 转图片</h2>
        <fieldset disabled={busy}>
          <label>
            转换范围
            <select aria-label="转换范围" value={selection} onChange={(e) => setSelection(e.target.value)}>
              <option value="current">当前页</option>
              <option value="all">全部 {doc.numPages} 页</option>
              <option value="custom">指定页码</option>
            </select>
          </label>
          {selection === "custom" && (
            <label>
              指定页码
              <input
                aria-label="指定页码"
                value={custom}
                onChange={(e) => setCustom(e.target.value)}
                placeholder="1,3-5"
              />
            </label>
          )}
          <label>
            清晰度
            <select aria-label="清晰度" value={scale} onChange={(e) => setScale(Number(e.target.value))}>
              <option value="1">标准 · 72 dpi</option>
              <option value="2">高清 · 144 dpi</option>
              <option value="3">超清 · 216 dpi</option>
            </select>
          </label>
          <label>
            图片格式
            <select aria-label="图片格式" value={format} onChange={(e) => setFormat(e.target.value)}>
              <option value="png">PNG</option>
              <option value="jpeg">JPEG</option>
            </select>
          </label>
          <label>
            图片主题
            <select aria-label="图片主题" value={theme} onChange={(e) => setTheme(e.target.value)}>
              <option value="normal">原色</option>
              <option value="gray">灰度</option>
              <option value="night">夜间</option>
            </select>
          </label>
          <label>
            文字水印
            <input
              value={stamp}
              maxLength={60}
              placeholder="留空则不添加"
              onChange={(e) => setStamp(e.target.value)}
            />
          </label>
          <label>
            <input type="checkbox" checked={annotated} onChange={(e) => setAnnotated(e.target.checked)} />
            包含标记
          </label>
          <label>
            <input type="checkbox" checked={code} onChange={(e) => setCode(e.target.checked)} />
            添加文件二维码
          </label>
          {code && (
            <div className="pdf-code">
              <QRCodeCanvas value={link.href} size={360} marginSize={4} ref={qr} />
              二维码指向此文件，访问需要原有权限。
            </div>
          )}
        </fieldset>
        <p role="status">{status || "多页图片将打包为 ZIP，每批最多 100 页。"}</p>
        <footer>
          <button type="button" onClick={close}>
            取消
          </button>
          <button className="pdf-primary" disabled={busy}>
            导出图片
          </button>
        </footer>
      </form>
    </dialog>
  );
}
