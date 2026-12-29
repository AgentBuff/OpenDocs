import { useEffect, useRef, useState } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";
import { api } from "../api.js";
import { startFileDownload } from "../interaction/fileDownload.js";
import { replaceText, replacementLines } from "./replaceText.js";
import { readForm, type FormPlan } from "./formFields.js";
import type { PdfRange } from "./pdfTools.js";
import { selectedTarget, type TextTarget } from "./textTargets.js";

async function hasFormFields(doc: PDFDocumentProxy) {
  const info = (await doc.getMetadata()).info as Record<string, unknown>;
  return !!(
    info.IsAcroFormPresent ||
    info.IsXFAPresent ||
    info.IsSignaturesPresent
  );
}

interface Props {
  id: string;
  doc: PDFDocumentProxy;
  title: string;
  current: number;
  selected?: PdfRange;
  close: () => void;
}

export function PdfReplaceDialog({
  id,
  doc,
  title,
  current,
  selected,
  close,
}: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const active = useRef<AbortController>();
  const [lines, setLines] = useState<TextTarget[]>([]);
  const [index, setIndex] = useState(0);
  const [value, setValue] = useState("");
  const [message, setMessage] = useState("正在检查文字和权限…");
  const [busy, setBusy] = useState(false);
  const [preserveSearch, setPreserveSearch] = useState(false);
  const [hasForm, setHasForm] = useState(false);
  const [form, setForm] = useState<FormPlan>();
  const [keepForm, setKeepForm] = useState(false);
  const [uploading, setUploading] = useState(false);
  const [saved, setSaved] = useState<{ id: string; title: string }>();
  const line = lines[index];
  const disabled =
    !line ||
    busy ||
    (keepForm && !form) ||
    !value.trim() ||
    value === line.text;
  async function check() {
    const access = await api.documentAccess(id);
    if (access.role !== "owner" && access.role !== "editor")
      throw new Error("没有编辑权限，无法导出副本。");
    if (
      access.watermark ||
      document.documentElement.dataset.enforcedWatermark === "true"
    )
      throw new Error("文件启用了安全水印，无法导出替换副本。");
  }
  useEffect(() => {
    dialog.current?.showModal();
    const request = new AbortController();
    active.current = request;
    setSaved(undefined);
    setBusy(false);
    setUploading(false);
    setHasForm(false);
    setKeepForm(false);
    setForm(undefined);
    setLines([]);
    void check()
      .then(() => {
        request.signal.throwIfAborted();
        const meta = hasFormFields(doc).catch(() => true);
        return Promise.all([replacementLines(doc, current), meta]);
      })
      .then(([items, hasFields]) => {
        if (request.signal.aborted) return;
        setHasForm(hasFields);
        const i = selectedTarget(items, selected);
        setLines(items);
        setIndex(i);
        setValue(items[i]!.text);
        setMessage("");
      })
      .catch((error) => {
        if (!request.signal.aborted) setMessage(String(error.message));
      });
    return () => request.abort();
  }, [id, doc, current, selected]);
  async function toggleForm(checked: boolean) {
    const signal = active.current?.signal;
    if (!signal || signal.aborted || busy) return;
    setKeepForm(checked);
    setMessage("");
    if (!checked || form) return;
    setBusy(true);
    setMessage("正在检查各页表单…");
    try {
      await check();
      signal.throwIfAborted();
      const plan = await readForm(doc, signal);
      signal.throwIfAborted();
      setForm(plan);
      setMessage("");
    } catch (error) {
      if (!signal.aborted)
        setMessage(error instanceof Error ? error.message : "表单读取失败。");
    } finally {
      if (!signal.aborted) setBusy(false);
    }
  }
  async function exportCopy(save: boolean) {
    const signal = active.current?.signal;
    if (!line || !signal || signal.aborted || disabled)
      return;
    setBusy(true);
    setMessage("正在复核权限…");
    try {
      const blob = await replaceText(
        doc,
        current,
        line,
        value,
        signal,
        check,
        (page) =>
          setMessage("正在生成第 " + page + " / " + doc.numPages + " 页…"),
        preserveSearch,
        keepForm ? form : undefined,
      );
      signal.throwIfAborted();
      const filename =
        title.replace(/\.pdf$/i, "").replace(/[\\/:*?"<>|\p{Cc}]/gu, "_") +
        "-替换副本.pdf";
      if (save) {
        if (blob.size > 32 * 1024 * 1024 - 64 * 1024)
          throw new Error("副本超过在线导入大小限制，请下载到本机。");
        setUploading(true);
        setMessage("正在保存到个人文件…");
        const { artifact } = await api.upload(
          new File([blob], filename, { type: "application/pdf" }),
          "strict",
        );
        if (!signal.aborted) setSaved(artifact);
        return;
      }
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = filename;
      startFileDownload(link);
      setTimeout(() => URL.revokeObjectURL(link.href), 30000);
      close();
    } catch (error) {
      if (!signal.aborted)
        setMessage(
          error instanceof Error ? error.message : "替换失败，请重试。",
        );
    } finally {
      if (!signal.aborted) {
        setBusy(false);
        setUploading(false);
      }
    }
  }
  function cancel() {
    active.current?.abort();
    close();
  }
  return (
    <dialog
      ref={dialog}
      className="pdf-dialog"
      aria-label="替换 PDF 原文"
      onCancel={(event) => {
        if (uploading) event.preventDefault();
        else cancel();
      }}
    >
      {saved ? (
        <>
          <h2>副本已保存到个人文件</h2>
          <p role="status">{saved.title}。原文件及其共享权限保持不变。</p>
          <footer>
            <button onClick={close}>返回原件</button>
            <a
              className="pdf-primary"
              href={"/?doc=" + encodeURIComponent(saved.id)}
            >
              打开副本
            </a>
          </footer>
        </>
      ) : (
        <>
          <h2>替换 PDF 原文</h2>
          <p>
            仅显示第 {current}{" "}
            页能独立定位的横排文字。替换整段时，新文字会缩小以适应原宽度。
          </p>
          <fieldset disabled={busy || !line}>
            <label>
              原文
              <select
                value={index}
                onChange={(e) => {
                  const i = Number(e.target.value);
                  setIndex(i);
                  setValue(lines[i]!.text);
                  if (!keepForm || form) setMessage("");
                }}
              >
                {lines.map((item, i) => (
                  <option key={i} value={i}>
                    {item.text}
                    {item.count > 1
                      ? `（第 ${item.occurrence} / ${item.count} 处，距页顶 ${Math.round(item.center[1] * 100)}%）`
                      : ""}
                  </option>
                ))}
              </select>
            </label>
            <label>
              替换为
              <input
                value={value}
                maxLength={96}
                onChange={(e) => setValue(e.target.value)}
              />
            </label>
          </fieldset>
          <label>
            <input
              type="checkbox"
              checked={preserveSearch}
              disabled={busy}
              onChange={(event) => setPreserveSearch(event.target.checked)}
            />
            保留其他横排文字的搜索和复制
          </label>
          <p>
            {preserveSearch
              ? "逐段检查可见文字。竖排、遮挡或无法核对的文字仍为图片。内容较多时仅恢复部分文字，部分遮挡的文字可能被复制。"
              : "正文仅新文字可搜索，其余内容转为图片。"}
          </p>
          {hasForm && (
            <label>
              <input
                type="checkbox"
                checked={keepForm}
                disabled={busy}
                onChange={(event) => void toggleForm(event.target.checked)}
              />
              保留可填写表单
            </label>
          )}
          {keepForm && form && (
            <p>
              已核对 {form.groups.size}{" "}
              个字段。保留当前值和选项，外观会重新绘制。请使用支持表单的 PDF
              阅读器填写。
            </p>
          )}
          {hasForm && !keepForm && (
            <p>表单仅保留页面上的静态外观，不能继续填写。</p>
          )}
          <p>
            原件保持不变。副本不含交互批注、链接、脚本和数字签名。请勿用于保密涂销。
          </p>
          <p>保存到个人文件会新建一份 PDF，不继承原件的协作者和分享链接。</p>
          {message && <p role="status">{message}</p>}
          <footer>
            <button disabled={uploading} onClick={cancel}>
              取消
            </button>
            <button disabled={disabled} onClick={() => void exportCopy(true)}>
              保存到个人文件
            </button>
            <button
              className="pdf-primary"
              disabled={disabled}
              onClick={() => void exportCopy(false)}
            >
              下载替换副本
            </button>
          </footer>
        </>
      )}
    </dialog>
  );
}
