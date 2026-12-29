/// <reference types="vite/client" />
import { useEffect, useRef, useState } from "react";
import { getDocument, TextLayer, type PDFDocumentProxy } from "pdfjs-dist";
import { authFetch } from "../auth/index.js";
import {loadPdf} from "./pdfSource.js";
import {PdfOfficeDialog} from "./PdfOfficeDialog.js";
import type { PdfSelection, WhiteboardReviewThread } from "@open-office/schema/api";
import { DocumentSharePanel } from "../chrome/DocumentSharePanel.js";
import { api, randomId } from "../api.js";
import { labels, palette, pageBudget, readRange, type PdfRange } from "./pdfTools.js";
import { installScan, scanPage, type Scan } from "./scanText.js";
import { PdfReplaceDialog } from "./PdfReplaceDialog.js";
import { PdfImageExport } from "./PdfImageExport.js";
import type { PdfProps } from "./PdfReader.js";
import "./pdf.css";


type Color = PdfSelection["color"];
type Style = PdfSelection["style"];
type Draft = { point: PdfRange; color: Color; body: string };
const errorText = (e: unknown) => (e instanceof Error ? e.message : "操作失败，请重试");
const pos = ([x, y, w, h]: number[]) => ({
  left: x! * 100 + "%",
  top: y! * 100 + "%",
  width: w! * 100 + "%",
  height: h! * 100 + "%",
});

export default function PdfStudio({ id, title, pages, role, onBack, reviews, onAccessChange, previewOnly }: PdfProps) {
  const source = "/api/artifacts/" + encodeURIComponent(id) + "/source";
  const [doc, setDoc] = useState<PDFDocumentProxy>();
  const [fatal, setFatal] = useState("");
  const [error, setError] = useState("");
  const [renderError, setRenderError] = useState("");
  const [attempt, retryRender] = useState(0);
  const [page, setPage] = useState(1);
  const [zoom, setZoom] = useState(0);
  const [width, setWidth] = useState(0);
  const [ready, setReady] = useState(false);
  const [color, setColor] = useState<Color>("yellow");
  const [ranges, setRanges] = useState<PdfRange[]>([]);
  const [paired, setPaired] = useState(false);
  const range = ranges[0];
  const [length, setLength] = useState(2);
  const span = paired ? Math.min(length, pages - page + 1) : 1;
  const spread = span > 1;
  const scans = useRef(new Map<number, Scan>());
  const recognizing = useRef<AbortController>();
  const [scanStatus, setScanStatus] = useState("");
  const [scanTarget, setScanTarget] = useState<number>();
  const [boxMode, setBoxMode] = useState(false);
  const [pick, setPick] = useState(false);
  const [draft, setDraft] = useState<Draft>();
  const [selected, select] = useState("");
  const [reply, setReply] = useState("");
  const [confirm, setConfirm] = useState<{ id: string; version: number; count: number }>();
  const [list, setList] = useState(true);
  const [share, setShare] = useState(false);
  const [office,setOffice] = useState(false);
  const [replacing,setReplacing] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [busy, setBusy] = useState(false);
  const area = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!busy) return;
    const protect = (event: BeforeUnloadEvent) => {
      event.preventDefault();
      event.returnValue = true;
    };
    window.addEventListener("beforeunload", protect);
    return () => window.removeEventListener("beforeunload", protect);
  }, [busy]);

  useEffect(() => {
    scans.current.clear();
    setScanTarget(undefined);
  }, [doc, previewOnly]);
  function nextScanPage() {
    const empty = Array.from(area.current?.querySelectorAll<HTMLElement>(".pdf-paper") ?? [])
      .find(sheet => !sheet.querySelector(".pdf-text")?.textContent?.trim());
    setScanTarget(empty ? Number(empty.dataset.page) : undefined);
  }
  async function recognize() {
    if (recognizing.current) {
      recognizing.current.abort();
      recognizing.current = undefined;
      setScanStatus("");
      return;
    }
    if (!doc || previewOnly || !scanTarget || !ready) return;
    const node = area.current?.querySelector<HTMLElement>('.pdf-paper[data-page="' + scanTarget + '"] .pdf-text');
    if (!node || node.textContent?.trim()) return;
    const request = recognizing.current = new AbortController();
    setScanStatus("正在读取第 " + scanTarget + " 页…");
    setError("");
    try {
      const result = await scanPage(doc, id, scanTarget, request.signal, setScanStatus);
      if (request.signal.aborted || !node.isConnected) return;
      installScan(node, result);
      if (!node.textContent?.trim()) throw new Error("未识别到可定位的文字，请改用框选区域。");
      if (scans.current.size >= 32) scans.current.delete(scans.current.keys().next().value!);
      scans.current.set(scanTarget, result);
      setBoxMode(false);
      setPick(false);
      setRanges([]);
      nextScanPage();
    } catch (err) {
      if (!request.signal.aborted) setError(errorText(err));
    } finally {
      if (recognizing.current === request) {
        recognizing.current = undefined;
        setScanStatus("");
      }
    }
  }
  const pending = useRef<{ key: string; threadId: string; messageId: string }>();
  const data = reviews.page;
  const viewer = data?.viewer;
  const write = !!viewer?.canComment && !busy;
  const threads = (data?.threads ?? []).filter((t) => !!t.anchor.pdf);
  const marks = threads.filter((t) => t.state === "open").map((t) => t.anchor.pdf!);
  const active = threads.find((t) => t.threadId === selected);
  useEffect(() => {
    if (previewOnly) return;
    const abort = new AbortController();
    let task: ReturnType<typeof getDocument> | undefined;
    void (async () => {
      try {
        const response = await authFetch(source, { signal: abort.signal, cache: "no-store" });
        if (response.status === 403) {
          onAccessChange?.();
          throw new Error("原件权限已变化，正在重新检查预览权限。");
        }
        if (!response.ok) throw new Error("无法读取 PDF 原件");
        const bytes = await response.arrayBuffer();
        if (abort.signal.aborted) return;
        task = loadPdf(bytes);
        const pdf = await task.promise;
        if (pdf.numPages !== pages) throw new Error("PDF 页数与导入结果不一致");
        if (!abort.signal.aborted) setDoc(pdf);
      } catch (err) {
        if (!abort.signal.aborted) setFatal(errorText(err));
      }
    })();
    return () => {
      abort.abort();
      void task?.destroy();
    };
  }, [source, pages, previewOnly]);
  useEffect(() => {
    const box = area.current!;
    const observer = new ResizeObserver(() => setWidth(box.clientWidth));
    observer.observe(box);
    return () => observer.disconnect();
  }, []);
  useEffect(() => {
    if ((!doc && !previewOnly) || !width) return;
    const abort = new AbortController();
    let live = true;
    const cancel: (() => void)[] = [];
    setReady(false);
    setScanStatus("");
    setScanTarget(undefined);
    setRenderError("");
    void (async () => {
      try {
        const sheets = area.current!.querySelectorAll<HTMLElement>(".pdf-paper");
        let pixelCount = 0;
        for (const sheet of sheets) {
        if (!doc) {
          const response = await authFetch("/api/artifacts/" + encodeURIComponent(id) + "/projection/pdf/" + sheet.dataset.page, {
            signal: abort.signal, cache: "no-store",
          });
          if (!response.ok || response.headers.get("content-type") !== "image/png") {
            if (live && [401,403,404,409].includes(response.status)) {
              sheets.forEach(node => node.querySelector(".pdf-host")?.replaceChildren());
              onAccessChange?.();
            }
            throw new Error("无法读取此页，请检查预览权限或联系管理员检查 PDF 渲染服务。");
          }
          const bitmap = await createImageBitmap(await response.blob());
          try {
            if (!live) return;
            const canvas = document.createElement("canvas");
            canvas.width = bitmap.width;
            canvas.height = bitmap.height;
            const context = canvas.getContext("2d");
            if (!context) throw new Error("无法显示预览");
            context.drawImage(bitmap, 0, 0);
            const scale = zoom ? zoom / 2 : Math.min(1, Math.max(0.1, (width - 64) / bitmap.width));
            sheet.style.width = bitmap.width * scale + "px";
            sheet.style.height = bitmap.height * scale + "px";
            sheet.querySelector(".pdf-host")!.replaceChildren(canvas);
          } finally { bitmap.close(); }
          continue;
        }
        const pdfPage = await doc.getPage(Number(sheet.dataset.page));
        if (!live) return;
        const base = pdfPage.getViewport({ scale: 1 });
        const scale = zoom || Math.min(1.55, Math.max(0.1, (width - 64) / base.width));
        const viewport = pdfPage.getViewport({ scale });
        const density = Math.min(2, Math.max(1, devicePixelRatio));
        // Keep layout and selection in CSS pixels. Limit only the canvas backing store.
        const ratio = span === 1 ? density : Math.min(density, Math.max(0.6,
          Math.sqrt(55_000_000 / span / (viewport.width * viewport.height))));
        pageBudget(viewport.width * ratio, viewport.height * ratio);
        pixelCount += viewport.width * viewport.height * ratio * ratio;
        if (pixelCount > 56_000_000) throw new Error("跨页范围过大，请缩小比例或减少页数");
        const canvas = document.createElement("canvas");
        canvas.width = Math.ceil(viewport.width * ratio);
        canvas.height = Math.ceil(viewport.height * ratio);
        const container = document.createElement("div");
        container.className = "pdf-text";
        container.style.setProperty("--total-scale-factor", String(scale * pdfPage.userUnit));
        sheet.style.width = viewport.width + "px";
        sheet.style.height = viewport.height + "px";
        sheet.querySelector(".pdf-host")!.replaceChildren(canvas, container);
        const layer = new TextLayer({ container, viewport, textContentSource: pdfPage.streamTextContent() });
        const render = pdfPage.render({ canvas, viewport, transform: [ratio, 0, 0, ratio, 0, 0] });
        cancel.push(() => { render.cancel(); layer.cancel(); });
        await Promise.all([render.promise, layer.render()]);
        if (!live) return;
        const scan = scans.current.get(Number(sheet.dataset.page));
        if (scan && !container.textContent?.trim()) installScan(container, scan);
        }
        if (live) { if (doc && !previewOnly) nextScanPage(); setReady(true); }
      } catch (err) {
        if (live) setRenderError(errorText(err));
      }
    })();
    return () => {
      live = false;
      abort.abort();
      recognizing.current?.abort();
      recognizing.current = undefined;
      cancel.forEach(stop => stop());
    };
  }, [doc, width, page, zoom, span, previewOnly, id, attempt]);
  useEffect(() => {
    area.current?.scrollTo(0, 0);
    setRanges([]);
    setPick(false);
    setBoxMode(false);
  }, [page, span]);
  useEffect(() => {
    if (!active || active.anchor.pdf?.page !== page || !ready) return;
    const marker = area.current?.querySelector("[data-active=true]");
    marker?.scrollIntoView({ block: "center", inline: "nearest" });
  }, [selected, page, ready, active?.threadId]);
  function locate(t: WhiteboardReviewThread) {
    if (t.anchor.pdf!.page < page || t.anchor.pdf!.page >= page + span) setPage(t.anchor.pdf!.page);
    select(t.threadId);
    setList(true);
    setReply("");
    setConfirm(undefined);
    setError("");
  }
  const linked = useRef(new URLSearchParams(location.search).get("reviewThread"));
  useEffect(() => {
    if (!data || !linked.current) return;
    const t = data.threads.find((item) => item.threadId === linked.current && item.anchor.pdf);
    if (t) locate(t);
    linked.current = null;
  }, [data]);
  function capture() {
    const sel = window.getSelection();
    const sheets = area.current;
    if (!sheets || pick || boxMode || !ready || busy || !sel) return;
    try {
      const layers = Array.from(sheets.querySelectorAll<HTMLElement>(".pdf-text"));
      if (!layers.some(layer => layer.contains(sel.anchorNode)) || !layers.some(layer => layer.contains(sel.focusNode))) {
        setRanges([]);
        return;
      }
      setRanges(layers.flatMap((node, i) => readRange(node, page + i) ?? []));
      setError("");
    } catch (e) {
      setRanges([]);
      setError(errorText(e));
    }
  }
  function go(n: number) {
    if (!Number.isInteger(n) || n < 1 || n > pages) return;
    setRanges([]);
    setPage(n);
    select("");
    setConfirm(undefined);
    setError("");
    setReply("");
  }
  async function change(action: () => Promise<void>) {
    if (!write) return;
    setBusy(true);
    setError("");
    try {
      await action();
      pending.current = undefined;
    } catch (e) {
      setError(errorText(e));
      onAccessChange?.();
    } finally {
      try { await reviews.refreshAfterWrite(); }
      finally { setBusy(false); }
    }
  }
  async function add(
    style: Style,
    point: PdfRange | undefined = range,
    body: string = labels[style],
    tone: Color = color,
  ) {
    if (!point || !data || !body.trim()) return;
    await change(async () => {
      const targets = style === "note" ? [point] : ranges;
      for (const [i, point] of targets.entries()) {
      const pdf = { ...point, style, color: tone };
      const [x, y] = point.rects[0]!;
      const key = JSON.stringify([pdf, body, data.revision]);
      if (pending.current?.key !== key) pending.current = { key, threadId: randomId(), messageId: randomId() };
      const { threadId, messageId } = pending.current;
      const next = await api.createWhiteboardReview(id, {
        threadId,
        messageId,
        anchor: { version: 1, revision: data.revision, x, y, pdf },
        body: body.trim(),
        mentions: [],
      });
      const item = next.threads.find((t) => t.threadId === threadId);
      // Each page has a separate review thread. Leave only the outstanding
      // range on failure so retry cannot duplicate an acknowledged page.
      setRanges(targets.slice(i + 1));
      if (item && i + 1 === targets.length) locate(item);
      }
      setDraft(undefined);
      setBoxMode(false);
      window.getSelection()?.removeAllRanges();
    });
  }
  function note() {
    setBoxMode(false);
    if (range) {
      setDraft({ point: range, color, body: "" });
      setList(true);
      return;
    }
    setPick(!pick);
    setError("");
  }
  const canMark = write && ready && !!range && !draft;
  return (
    <main
      className="pdf-studio"
      aria-label="在线 PDF"
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Escape") {
          setPick(false);
          setBoxMode(false);
          setRanges([]);
          setConfirm(undefined);
        }
      }}
    >
      <header>
        <button onClick={onBack} disabled={busy}>返回文件列表</button>
        {busy && <small role="status">正在保存批注…</small>}
        <span className="pdf-tag">PDF</span>
        <strong>{title}</strong>
        {role === "viewer" && <small>只读</small>}
        <button onClick={() => setList(!list)} aria-expanded={list}>
          批注列表
        </button>
        {previewOnly ? <small>受限预览 · 仅按页查看</small> : <>
        {role !== "viewer" && <button disabled={!doc || !ready || busy || !!draft} onClick={() => setReplacing(true)}>替换原文</button>}
        <button disabled={!doc} onClick={() => setExporting(true)}>
          PDF 转图片
        </button>
        <button disabled={!doc} onClick={()=>setOffice(true)}>PDF 转 Office</button>
        {doc && (
          <a href={source} download>
            下载原件
          </a>
        )}
        </>}
        <button className="pdf-primary" onClick={() => setShare(!share)}>
          分享
        </button>
      </header>
      <div
        className="pdf-toolbar"
        role="toolbar"
        aria-label="PDF 工具栏"
        onMouseDown={(e) => {
          if ((e.target as HTMLElement).closest("button")) e.preventDefault();
        }}
      >
        <button aria-label="上一页" disabled={page <= 1} onClick={() => go(page - 1)}>
          ‹
        </button>
        <input
          type="number"
          aria-label="页码"
          min={1}
          max={pages}
          key={page}
          defaultValue={page}
          onBlur={(e) => {
            go(Number(e.target.value));
            e.target.value = String(page);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") e.currentTarget.blur();
          }}
        />{" "}
        / {pages}
        <button aria-label="下一页" disabled={page >= pages} onClick={() => go(page + 1)}>
          ›
        </button>
        <select
          aria-label="缩放比例"
          value={zoom}
          onChange={(e) => {
            setZoom(Number(e.target.value));
            setRanges([]);
            setError("");
          }}
        >
          <option value={0}>适合宽度</option>
          {[0.5, 0.75, 1, 1.25, 1.5, 2, 3].map((n) => (
            <option key={n} value={n}>
              {n * 100}%
            </option>
          ))}
        </select>
        <i />
        {!previewOnly && pages > 1 && <button type="button" disabled={busy || !!draft || (!paired && page === pages)}
          aria-pressed={paired} onClick={() => { setError(""); setPaired(!paired); }}>跨页选取</button>}
        {spread && <select aria-label="连续选取页数" disabled={busy || !!draft} value={span} onChange={e => { setLength(Number(e.target.value)); setError(""); }}>
          {Array.from({length: Math.min(31, pages-page)}, (_,i) => <option key={i} value={i+2}>{i+2} 页</option>)}
        </select>}
        {scanTarget && !previewOnly && <button type="button" disabled={!ready || busy || !!draft}
          title="本机识别中英文，识别后可拖选文字。批注前请核对原图。"
          onClick={() => void recognize()}>{scanStatus ? "取消识别" : "识别第 " + scanTarget + " 页文字"}</button>}
        <button type="button" aria-pressed={boxMode} disabled={!write || !!draft || !ready}
          onClick={() => { setPick(false); setBoxMode(!boxMode); setRanges([]); }}>框选区域</button>
        {(["highlight", "underline", "strikeout"] as const).map((style) => (
          <button key={style} disabled={!canMark} onClick={() => void add(style)}>
            {labels[style]}
          </button>
        ))}
        <button disabled={!write || !ready || !!draft || ranges.length > 1} aria-pressed={pick} onClick={note}>
          添加批注
        </button>
        <i />
        {(Object.keys(palette) as Color[]).map((c) => (
          <button
            key={c}
            className="pdf-color"
            aria-label={palette[c][0]}
            aria-pressed={color === c}
            disabled={!write}
            onClick={() => setColor(c)}
          >
            <span style={{ background: palette[c][1] }} />
          </button>
        ))}
      </div>
      {(fatal || renderError || error || reviews.problem) && (
        <div className="pdf-alert" role="alert">
          {fatal || renderError || error || reviews.problem}
          {!fatal && renderError && <button type="button" onClick={() => retryRender(n => n + 1)}>重新加载此页</button>}
        </div>
      )}
      <div className="pdf-workspace">
        <div ref={area} className="pdf-area">
          {!ready && !fatal && !renderError && <div role="status">正在加载第 {page} 页…</div>}
          {Array.from({length: span}, (_,i) => page+i).map(page => <div key={page}
            className="pdf-paper"
            data-ready={ready}
            data-page={page}
            onPointerUp={capture}
            onKeyUp={capture}
          >
            <div className="pdf-host" />
            {threads
              .filter((t) => t.anchor.pdf!.page === page && (t.state === "open" || t === active))
              .flatMap((t) => {
                const m = t.anchor.pdf!;
                return m.rects.map((r, i) => (
                  <div
                    key={t.threadId + "-" + i}
                    data-active={t === active}
                    className={"pdf-mark " + m.style}
                    style={{ ...pos(r), color: palette[m.color][1] }}
                  >
                    {!i && (
                      <button
                        aria-label={"定位批注 " + (m.quote || t.messages[0]?.body)}
                        onClick={() => locate(t)}
                      >
                        ●
                      </button>
                    )}
                  </div>
                ));
              })}
            {ranges.find(r => r.page === page)?.rects.map((r, i) => <div className="pdf-range" key={i} style={pos(r)} />)}
            {boxMode && write && <AreaSelection page={page} onSelect={point => setRanges(point ? [point] : [])} />}
            {pick && (
              <div
                className="pdf-pick"
                aria-label="选择批注位置"
                onClick={(e) => {
                  const r = e.currentTarget.getBoundingClientRect();
                  const x = Math.min(0.97, Math.max(0, (e.clientX - r.x) / r.width)),
                    y = Math.min(0.97, Math.max(0, (e.clientY - r.y) / r.height));
                  setDraft({ point: { page, rects: [[x, y, 0.03, 0.03]], quote: "" }, color, body: "" });
                  setPick(false);
                  setList(true);
                }}
              />
            )}
          </div>)}
        </div>
        {list && (
          <aside aria-label="PDF 批注">
            <h2>
              批注 <small>{threads.length}</small>
            </h2>
            {draft && (
              <form
                onSubmit={(e) => {
                  e.preventDefault();
                  void add("note", draft.point, draft.body, draft.color);
                }}
              >
                <small>第 {draft.point.page} 页</small>
                <blockquote>{draft.point.quote || "页面位置"}</blockquote>
                <textarea
                  autoFocus
                  aria-label="批注内容"
                  disabled={busy}
                  maxLength={2000}
                  value={draft.body}
                  onChange={(e) => setDraft({ ...draft, body: e.target.value })}
                />
                <footer>
                  <button
                    type="button"
                    disabled={busy}
                    onClick={() => {
                      setDraft(undefined);
                      setRanges([]);
                    }}
                  >
                    取消批注
                  </button>
                  <button className="pdf-primary" disabled={!write || !draft.body.trim()}>
                    发布批注
                  </button>
                </footer>
              </form>
            )}
            {!threads.length && !draft && (
              <p>{write ? "选中文字添加标记，或点「添加批注」在页面上选位置。" : "还没有批注"}</p>
            )}
            {threads.map((t) => {
              const m = t.anchor.pdf!;
              return (
                <article key={t.threadId} className={t === active ? "is-current" : ""}>
                  <button
                    className="pdf-jump"
                    aria-label={"查看原文 " + (m.quote || t.messages[0]?.body)}
                    onClick={() => locate(t)}
                  >
                    第 {m.page} 页 · {labels[m.style]} {t.state === "resolved" ? "· 已解决" : ""}
                    {m.quote && <blockquote style={{ borderColor: palette[m.color][1] }}>{m.quote}</blockquote>}
                  </button>
                  {t.messages.map((message, i) => (
                    <p key={message.messageId}>
                      <small>{message.authorId}</small> {i || m.style === "note" ? message.body : ""}
                    </p>
                  ))}
                  {active === t && write && (
                    <>
                      {t.state === "open" && (
                        <form
                          onSubmit={(e) => {
                            e.preventDefault();
                            void change(async () => {
                              const key = JSON.stringify([t.threadId, reply]);
                              if (pending.current?.key !== key)
                                pending.current = { key, threadId: t.threadId, messageId: randomId() };
                              await api.replyReview(id, t.threadId, {
                                messageId: pending.current.messageId,
                                body: reply.trim(),
                                mentions: [],
                              });
                              setReply("");
                            });
                          }}
                        >
                          <input
                            aria-label="回复内容"
                            placeholder="回复批注"
                            maxLength={2000}
                            value={reply}
                            onChange={(e) => setReply(e.target.value)}
                          />
                          <button disabled={!reply.trim()}>回复</button>
                        </form>
                      )}
                      {role !== "viewer" && (
                        <button
                          onClick={() =>
                            void change(() =>
                              api.updateReview(
                                id,
                                t.threadId,
                                t.state === "open" ? "resolved" : "open",
                                t.stateVersion,
                              ),
                            )
                          }
                        >
                          {t.state === "open" ? "解决批注" : "重新打开"}
                        </button>
                      )}
                      {(viewer?.userId === t.authorId || role === "owner") &&
                        (confirm?.id === t.threadId ? (
                          <footer>
                            <button onClick={() => setConfirm(undefined)}>取消删除</button>
                            <button
                              className="pdf-delete"
                              onClick={() =>
                                void change(async () => {
                                  setConfirm(undefined);
                                  await api.deletePdfReview(id, t.threadId, confirm.version, confirm.count);
                                  select("");
                                })
                              }
                            >
                              确认删除批注
                            </button>
                          </footer>
                        ) : (
                          <button
                            className="pdf-delete"
                            onClick={() =>
                              setConfirm({ id: t.threadId, version: t.stateVersion, count: t.messages.length })
                            }
                          >
                            删除批注
                          </button>
                        ))}
                    </>
                  )}
                </article>
              );
            })}
          </aside>
        )}
      </div>
      <div className="pdf-status" role="status">
        {scanStatus || (pick
          ? "请在原文上单击选择位置"
          : ranges.length > 1 ? "已跨页选取，标注将按页分别保存"
          : boxMode ? range ? "已框选区域，可添加标注" : "在扫描件或图片上拖动框选标注区域"
          : range
            ? "已选 " + [...range.quote].length + " 个字符"
            : "第 " + page + (spread ? "–" + (page+span-1) : "") + " 页，共 " + pages + " 页" + (scans.current.has(page) ? " · 已本机识别，请核对原图后标注" : ""))}
      </div>
      {office && doc && <PdfOfficeDialog initial="docx" source={{id,title,doc,current:page}} close={()=>setOffice(false)} />}
      {replacing && doc && !previewOnly && role !== "viewer" &&
        <PdfReplaceDialog id={id} doc={doc} title={title} current={range?.page ?? page} selected={range} close={()=>setReplacing(false)} />}
      {exporting && doc && (
        <PdfImageExport
          id={id}
          title={title}
          doc={doc}
          current={page}
          marks={marks}
          close={() => setExporting(false)}
        />
      )}
      {share && (
        <DocumentSharePanel
          id={id}
          role={role}
          kind="PDF"
          revision={data?.revision ?? null}
          onClose={() => setShare(false)}
        />
      )}
    </main>
  );
}

function AreaSelection({page,onSelect}:{page:number;onSelect:(point:PdfRange|null)=>void}) {
  const start = useRef<[number, number]>();
  function relative(event: React.PointerEvent<HTMLDivElement>): [number, number] {
    const rect = event.currentTarget.getBoundingClientRect();
    return [Math.max(0, Math.min(1, (event.clientX - rect.x) / rect.width)),
      Math.max(0, Math.min(1, (event.clientY - rect.y) / rect.height))];
  }
  function move(event: React.PointerEvent<HTMLDivElement>) {
    if (!start.current || !event.currentTarget.hasPointerCapture(event.pointerId)) return;
    const [x0, y0] = start.current;
    const [x, y] = relative(event);
    const w = Math.abs(x0 - x), h = Math.abs(y0 - y);
    onSelect(w < 0.002 || h < 0.002 ? null : {page, quote:"〔框选区域〕",
      rects:[[Math.min(x0,x), Math.min(y0,y), w,h]]});
  }
  return <div className="pdf-pick pdf-region" aria-label="框选标注区域"
    onPointerDown={event => {
      if (event.button !== 0 || !event.isPrimary) return;
      event.currentTarget.setPointerCapture(event.pointerId);
      start.current = relative(event);
      onSelect(null);
    }} onPointerMove={move}
    onPointerUp={event => { move(event); start.current = undefined; }}
    onPointerCancel={() => { start.current = undefined; onSelect(null); }} />;
}
