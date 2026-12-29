import { startFileDownload } from "../interaction/fileDownload.js";
import { useEffect, useRef, useState } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { api } from "../api.js";
import { formatNames, type OfficeFormat } from "./officeLayout.js";
import { rangePages } from "./pdfTools.js";
import "./officeDialog.css";

type Source = { id: string; title: string; doc: PDFDocumentProxy; current: number };
type Props = { initial: OfficeFormat; source?: Source; close: () => void };
type Loaded = { doc: PDFDocumentProxy; name: string };

export function PdfOfficeDialog({ initial, source, close }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const active = useRef<AbortController | null>(null);
  const [format, setFormat] = useState(initial);
  const [file, setFile] = useState<File>();
  const [loaded, setLoaded] = useState<Loaded>();
  const [range, setRange] = useState("all");
  const [custom, setCustom] = useState(String(source?.current ?? 1));
  const [mode, setMode] = useState<"edit" | "image">("edit");
  const [ocr, setOcr] = useState(true);
  const [error, setError] = useState("");
  const [progress, setProgress] = useState("");
  const busy = !!progress;
  const image = mode === "image" && format !== "xlsx";
  const doc = source?.doc ?? loaded?.doc;
  const title = source?.title ?? loaded?.name;
  useEffect(() => {
    const element = dialog.current!;
    element.showModal();
    return () => {
      active.current?.abort();
      element.close();
    };
  }, []);
  useEffect(() => {
    if (!file) return;
    let alive = true;
    let task: ReturnType<typeof import("./pdfSource.js").loadPdf> | undefined;
    void (async () => {
      if (file.size > 100 * 1024 * 1024) throw new Error("文件超过 100 MB，请先拆分 PDF。");
      const { loadPdf } = await import("./pdfSource.js");
      const buffer = await file.arrayBuffer();
      if (!alive) return;
      task = loadPdf(buffer);
      const pdf = await task.promise;
      if (alive) setLoaded({ doc: pdf, name: file.name });
    })().catch((e: Error) => {
      if (alive)
        setError(
          e.name === "PasswordException"
            ? "无法打开加密 PDF。"
            : e.message.includes("100 MB")
              ? e.message
              : "无法读取文件，请选择有效的 PDF。",
        );
    });
    return () => {
      alive = false;
      void task?.destroy();
    };
  }, [file]);
  async function checkAccess() {
    if (!source) return;
    const access = await api.documentAccess(source.id);
    if (access.role === "viewer" && !access.security.allowCopy) throw new Error("文件已禁止复制或导出。");
    if (access.watermark) throw new Error("该文件启用了安全水印，请使用带水印的 PDF 转图片。");
  }
  async function run() {
    if (active.current || !doc) return;
    const controller = (active.current = new AbortController());
    const { signal } = controller;
    setError("");
    setProgress("正在检查页码…");
    try {
      const numbers = rangePages(
        range === "custom" ? custom : range === "current" ? String(source?.current ?? 1) : "1-" + doc.numPages,
        doc.numPages,
      );
      await checkAccess();
      signal.throwIfAborted();
      const { readOfficePages } = await import("./readOfficePages.js");
      const pages = await readOfficePages(doc, numbers, format, mode, ocr, signal, setProgress, checkAccess);
      setProgress("正在生成 " + formatNames[format] + " 文件…");
      const blob =
        format === "docx"
          ? (await import("./officeWord.js")).writeWord(pages)
          : format === "xlsx"
            ? (await import("./officeExcel.js")).writeExcel(pages)
            : (await import("./officeSlides.js")).writeSlides(pages);
      signal.throwIfAborted();
      await checkAccess();
      signal.throwIfAborted();
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download =
        ((title ?? "")
          .replace(/\.pdf$/i, "")
          .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_")
          .trim() || "文档") +
        "." +
        format;
      startFileDownload(link);
      setTimeout(() => URL.revokeObjectURL(link.href), 30000);
      close();
    } catch (e) {
      if (!signal.aborted) setError(e instanceof Error ? e.message : "转换失败，请重新选择文件。");
    } finally {
      active.current = null;
      if (!signal.aborted) setProgress("");
    }
  }
  const cancel = () => {
    active.current?.abort();
    close();
  };
  return (
    <dialog
      ref={dialog}
      className="pdf-office"
      aria-labelledby="office-heading"
      onCancel={(e) => {
        e.preventDefault();
        cancel();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <h2 id="office-heading">PDF 转 Office</h2>
      <p>文件在本机转换，原件和批注保持不变。</p>
      <fieldset
        disabled={busy}
        onChange={() => {
          if (doc) setError("");
        }}
      >
        {!source && (
          <label>
            本地 PDF
            <input
              type="file"
              accept="application/pdf,.pdf"
              onChange={(e) => {
                const next = e.target.files?.[0];
                if (!next) return;
                setError("");
                setLoaded(undefined);
                setFile(next);
                setRange("all");
                e.target.value = "";
              }}
            />
          </label>
        )}
        {doc && (
          <div className="pdf-office__source">
            <strong>{title}</strong>
            <span>共 {doc.numPages} 页</span>
          </div>
        )}
        <label>
          目标格式
          <select aria-label="目标格式" value={format} onChange={(e) => setFormat(e.target.value as OfficeFormat)}>
            {Object.entries(formatNames).map(([type, label]) => (
              <option value={type} key={type}>
                {label} (.{type})
              </option>
            ))}
          </select>
        </label>
        <label>
          转换范围
          <select aria-label="转换范围" value={range} onChange={(e) => setRange(e.target.value)}>
            <option value="all">全部页面</option>
            {source && <option value="current">当前页（第 {source.current} 页）</option>}
            <option value="custom">指定页码</option>
          </select>
        </label>
        {range === "custom" && (
          <label>
            指定页码
            <input
              type="text"
              value={custom}
              onChange={(e) => setCustom(e.target.value)}
              placeholder="例如 1,3-5"
            />
          </label>
        )}
        {format !== "xlsx" && (
          <label>
            输出方式
            <select
              aria-label="输出方式"
              value={mode}
              onChange={(e) => setMode(e.target.value === "image" ? "image" : "edit")}
            >
              <option value="edit">可编辑文字</option>
              <option value="image">保留原版式（整页图片）</option>
            </select>
          </label>
        )}
        {!image && (
          <label className="pdf-office__check">
            <input type="checkbox" checked={ocr} onChange={(e) => setOcr(e.target.checked)} />
            识别扫描页文字（中英文 OCR）
          </label>
        )}
      </fieldset>
      <p>
        {image
          ? "每页保留为一张图片，文字不可单独编辑。"
          : format === "xlsx"
            ? "每页生成一个工作表，分开识别有完整边框的表格。无线框或边框残缺时按文字位置推断行列。请核对合并单元格、编号和金额。"
            : "按页面位置还原文字与背景。复杂字体、旋转文字和多栏排版可能偏移。"}
        {!image && (ocr ? " 扫描页仅保留识别出的文字。" : " 无文本层的页面保留为图片。")} 按所选顺序合并输出，图片总量上限 100 MB。
      </p>
      <footer>
        <span role={error ? "alert" : "status"}>{error || progress || (file && !doc ? "正在读取 PDF…" : "")}</span>
        <button type="button" onClick={cancel}>
          取消
        </button>
        <button type="button" className="pdf-office__run" disabled={!doc || busy} onClick={() => void run()}>
          转换并下载
        </button>
      </footer>
    </dialog>
  );
}
