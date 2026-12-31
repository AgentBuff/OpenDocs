import { downloadAuthenticatedFile } from "../auth/index.js";
import { useAssetSource } from "../hooks/useAssetSource.js";
import { useEffect, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent, type MouseEvent, type PointerEvent } from "react";
import type { GridRange, SheetMedia } from "@open-office/schema/artifact";
import type { ArtifactAsset } from "@open-office/schema/api";
import { cellRef, deleteMediaCommand, mergedAnchor, parseCellRef, upsertMediaCommand, type CellCoordinate } from "@open-office/spreadsheet-ui";
import { navigateMenu } from "./menuNavigation.js";
import { useContextMenuPosition } from "../chrome/useContextMenuPosition.js";
import { api } from "../api.js";
import type { useSpreadsheetSession } from "./useSpreadsheetSession.js";
import "./spreadsheet-media.css";

type Session = ReturnType<typeof useSpreadsheetSession>;
export type MediaKind = SheetMedia["relationship"];
export const mediaLabels = { cellImage: "单元格图片", floatingImage: "浮动图片", attachment: "本地文件" } as const;
const formats = ["image/png", "image/jpeg", "image/gif", "image/webp"];
const lastRow = 1048575, lastColumn = 16383;

function atCell({ row, column }: CellCoordinate, floating: boolean): GridRange {
  return { startRow: row, startColumn: column, endRow: Math.min(lastRow, row + (floating ? 5 : 0)),
    endColumn: Math.min(lastColumn, column + (floating ? 2 : 0)) };
}

export function useMediaPicker(id: string, session: Session, notice: (text: string) => void, revealFloating: () => void) {
  const input = useRef<HTMLInputElement>(null);
  const mounted = useRef(false);
  useEffect(() => { mounted.current = true; return () => { mounted.current = false; }; }, []);
  const pending = useRef<{ sheetId: string; revision: number; kind: MediaKind; anchor: GridRange }>();
  const [busy, setBusy] = useState(false);
  const open = (kind: MediaKind, cell: CellCoordinate) => {
    const sheet = session.model?.sheets.find(s => s.id === session.activeSheetId);
    if (!sheet || !input.current || busy) return;
    const point = mergedAnchor(cell, sheet.metadata.mergedRanges);
    if (kind !== "floatingImage" && sheet.metadata.media.some(m => m.relationship !== "floatingImage"
        && m.anchor.startRow === point.row && m.anchor.startColumn === point.column)) {
      notice("该单元格已有图片或附件，请先移动或删除原有内容");
      return;
    }
    pending.current = { sheetId: sheet.id, revision: session.revision, kind, anchor: atCell(point, kind === "floatingImage") };
    input.current.accept = kind === "attachment" ? "" : formats.join(",");
    input.current.click();
  };
  async function insert(file: File) {
    const target = pending.current;
    if (!target || busy) return;
    setBusy(true);
    let uploaded: string | undefined;
    try {
      if (!file.size || file.size > 32 * 1024 * 1024) throw new Error("请选择非空且不超过 32 MB 的文件");
      if (target.kind !== "attachment") {
        if (!formats.includes(file.type)) throw new Error("图片仅支持 PNG、JPEG、GIF 和 WebP");
        try { (await createImageBitmap(file)).close(); } catch { throw new Error("无法读取图片，请检查文件是否损坏"); }
      }
      const asset = await api.uploadAsset(id, file, file.name);
      uploaded = asset.assetId;
      const expectedSnapshot = session.offlineSession.readState().snapshot?.artifact;
      if (!mounted.current || expectedSnapshot?.revision !== target.revision) {
        throw new Error("上传期间表格已更改，请重新选择位置");
      }
      const ok = await session.submit([upsertMediaCommand(target.sheetId, {
        id: crypto.randomUUID(), relationship: target.kind, anchor: target.anchor, contentType: asset.contentType, target: uploaded,
      })], "local", { expectedSnapshot });
      if (ok) {
        uploaded = undefined;
        if (target.kind === "floatingImage") revealFloating();
      } else notice("未能插入文件，请检查权限和表格版本");
    } catch (error) {
      notice(error instanceof Error ? error.message : "上传失败，请重试");
    } finally {
      if (uploaded) await api.deleteAsset(id, uploaded).catch(() => notice("插入失败，未引用的上传文件暂未清理"));
      setBusy(false);
    }
  }
  return { open, busy, input: <>
    <input hidden type="file" ref={input} aria-label="选择表格文件" onChange={e => {
      const file = e.currentTarget.files?.[0];
      e.currentTarget.value = "";
      if (file) void insert(file);
    }} />
    {busy && <div className="ss-media-progress" role="status">正在插入文件…</div>}
  </> };
}

type Geometry = {
  rows: { top(row: number): number; rowAt(y: number): number };
  cols: { left(column: number): number; colAt(x: number): number };
};
type ItemProps = { item: SheetMedia; name: string; url: string; show(): void; context: MediaContext; update?(anchor: GridRange): void };
const address = (item: SheetMedia) => cellRef(item.anchor.startRow, item.anchor.startColumn);
function move(range: GridRange, row: number, column: number, resize: boolean): GridRange {
  if (resize) return { ...range, endRow: Math.min(lastRow, Math.max(range.startRow, row)),
    endColumn: Math.min(lastColumn, Math.max(range.startColumn, column)) };
  const height = range.endRow - range.startRow, width = range.endColumn - range.startColumn;
  const startRow = Math.max(0, Math.min(lastRow - height, row));
  const startColumn = Math.max(0, Math.min(lastColumn - width, column));
  return { startRow, startColumn, endRow: startRow + height, endColumn: startColumn + width };
}
type MediaContext = (event: MouseEvent<HTMLButtonElement> | KeyboardEvent<HTMLButtonElement>) => void;
// A snapshot refresh can recreate unchanged media objects. Compare every field
// that defines the action target so unrelated edits do not dismiss its menu.
function sameMedia(a: SheetMedia, b: SheetMedia) {
  return a === b || (a.id === b.id && a.relationship === b.relationship
    && a.target === b.target && a.contentType === b.contentType
    && a.anchor.startRow === b.anchor.startRow && a.anchor.startColumn === b.anchor.startColumn
    && a.anchor.endRow === b.anchor.endRow && a.anchor.endColumn === b.anchor.endColumn);
}

type MediaTarget = { item: SheetMedia; trigger: HTMLButtonElement; x: number; y: number };
function isContextKey(event: KeyboardEvent) {
  return event.key === "ContextMenu" || (event.shiftKey && event.key === "F10");
}

// Keep the original asset, with an independent drawing id and a visible offset.
function floatingCopy(item: SheetMedia, media: SheetMedia[]): SheetMedia {
  const { startRow, startColumn } = item.anchor;
  const base = item.relationship === "floatingImage" ? item.anchor : atCell({ row: startRow, column: startColumn }, true);
  const occupied = new Set(media.filter(m => m.relationship === "floatingImage").map(address));
  const rowStep = base.endRow === lastRow ? -1 : 1;
  const colStep = base.endColumn === lastColumn ? -1 : 1;
  // Repeating Copy on the same source should leave the previous copy reachable.
  for (let i = 1; i <= occupied.size + 1; i++) {
    const anchor = move(base, startRow + i * rowStep, startColumn + i * colStep, false);
    if (!occupied.has(cellRef(anchor.startRow, anchor.startColumn))) {
      return { ...item, id: crypto.randomUUID(), relationship: "floatingImage", anchor };
    }
  }
  throw new Error("请移动附近的浮动图片后再复制。");
}

function MediaContextMenu({ target, name, url, preview, save, copy, remove, cellMenu, close, canDownload }: {
  canDownload: boolean; copy(): SheetMedia;
  target: MediaTarget; name?: string; url: string; preview(): void;
  save?: (item: SheetMedia) => Promise<boolean>; remove?: () => Promise<boolean>;
  cellMenu?: (row: number, column: number, position: { x: number; y: number }) => void;
  close(): void;
}) {
  const { item, trigger, x, y } = target;
  const { startRow: row, startColumn: column } = item.anchor;
  const attachment = item.relationship === "attachment";
  const floating = item.relationship === "floatingImage";
  const ref = useRef<HTMLDivElement>(null);
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  useContextMenuPosition(ref, target);
  useLayoutEffect(() => { ref.current?.querySelector("button")?.focus({ preventScroll: true }); }, []);
  function dismiss() {
    close();
    trigger.focus({ preventScroll: true });
  }
  async function change(operation: () => Promise<boolean>) {
    if (busy) return;
    setBusy(true);
    try {
      if (await operation()) dismiss();
      else setError("操作未完成，请检查目标位置、权限和表格版本。");
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "操作未完成，请重试。");
    } finally { setBusy(false); }
  }
  function keyboard(event: KeyboardEvent<HTMLDivElement>) {
    event.stopPropagation();
    if (event.key === "Escape" || event.key === "Tab") {
      event.preventDefault();
      dismiss();
      return;
    }
    navigateMenu(event);
  }
  return <>
    <div className="ss__ctxmenu-overlay" onPointerDown={dismiss} onContextMenu={event => event.preventDefault()} />
    <div ref={ref} role="menu" className="ss__ctxmenu ss-media-menu" aria-label={mediaLabels[item.relationship] + "操作"}
      onContextMenu={event => event.preventDefault()} onKeyDown={keyboard}>
      <button type="button" role="menuitem" onClick={() => { dismiss(); preview(); }}>{attachment ? "附件详情" : "预览图片"}</button>
      {!attachment && save && <>
        <button type="button" role="menuitem" disabled={busy} onClick={() => void change(() => save(copy()))}>复制图片</button>
        <button type="button" role="menuitem" disabled={busy} onClick={() => void change(() => save({
          ...item, relationship: floating ? "cellImage" : "floatingImage", anchor: atCell({ row, column }, !floating),
        }))}>转为{floating ? "单元格图片" : "浮动图片"}</button>
      </>}
      {canDownload && <button type="button" role="menuitem" disabled={busy} onClick={() => void change(async () => {
        await downloadAuthenticatedFile(url, name ?? (attachment ? "附件" : "图片"));
        return true;
      })}>下载原文件</button>}
      {!floating && cellMenu && <button type="button" role="menuitem" onClick={() => {
        dismiss();
        cellMenu(row, column, { x, y });
      }}>单元格操作</button>}
      {remove && <button type="button" role="menuitem" className="ss-media-delete" disabled={busy}
        onClick={() => void change(remove)}>删除{attachment ? "附件" : "图片"}</button>}
      {error && <div role="alert">{error}</div>}
    </div>
  </>;
}

function FloatingImage({ rows, cols, item, name, url, show, context, update }: Geometry & ItemProps) {
  const source = useAssetSource(url);
  const [preview, setPreview] = useState<GridRange>();
  const drag = useRef<{ x: number; y: number; resize: boolean; pointer: number; original: GridRange }>();
  const moved = useRef(false);
  const range = preview ?? item.anchor;
  const left = cols.left(range.startColumn), top = rows.top(range.startRow);
  const width = cols.left(range.endColumn + 1) - left, height = rows.top(range.endRow + 1) - top;
  function pointerMove(e: PointerEvent<HTMLButtonElement>) {
    const start = drag.current;
    if (!start || start.pointer !== e.pointerId) return;
    const dx = e.clientX - start.x, dy = e.clientY - start.y;
    if (!moved.current && Math.hypot(dx, dy) < 4) return;
    moved.current = true;
    const a = start.original;
    const col = start.resize ? a.endColumn : a.startColumn, row = start.resize ? a.endRow : a.startRow;
    const x = (cols.left(col) + cols.left(col + 1)) / 2 + dx;
    const y = (rows.top(row) + rows.top(row + 1)) / 2 + dy;
    setPreview(move(a, rows.rowAt(Math.max(0, y)), cols.colAt(Math.max(0, x)), start.resize));
  }
  return <button type="button" className="ss-floating" style={{ left, top, width, height }}
    aria-label={"浮动图片 " + address(item)} title={update ? name + " · 拖动移动，拖右下角调整大小" : name}
    aria-haspopup="menu" onContextMenu={context}
    onPointerDown={e => {
      moved.current = false;
      e.stopPropagation();
      if (!update || e.button !== 0) return;
      e.currentTarget.setPointerCapture(e.pointerId);
      drag.current = { x: e.clientX, y: e.clientY, resize: (e.target as HTMLElement).hasAttribute("data-resize"),
        pointer: e.pointerId, original: item.anchor };
    }}
    onPointerMove={pointerMove} onPointerUp={e => {
      e.stopPropagation();
      if (drag.current?.pointer !== e.pointerId) return;
      if (preview && drag.current.original === item.anchor) update?.(preview);
      drag.current = undefined;
      setPreview(undefined);
    }}
    onLostPointerCapture={() => { drag.current = undefined; setPreview(undefined); }}
    onClick={e => { if (!moved.current || !e.detail) show(); }}
    onKeyDown={e => {
      e.stopPropagation();
      if (isContextKey(e)) return context(e);
      if (!e.key.startsWith("Arrow")) return;
      e.preventDefault();
      if (!update) return;
      const dx = Number(e.key === "ArrowRight") - Number(e.key === "ArrowLeft");
      const dy = Number(e.key === "ArrowDown") - Number(e.key === "ArrowUp");
      update(move(range, (e.shiftKey ? range.endRow : range.startRow) + dy,
        (e.shiftKey ? range.endColumn : range.startColumn) + dx, e.shiftKey));
    }}>
    <img loading="lazy" draggable={false} alt={name} src={source || undefined} />
    {update && <span data-resize="" title="调整图片大小" />}
  </button>;
}

function MediaDialog({ item, asset, url, save, remove, close, canDownload }: {
  canDownload: boolean;
  item: SheetMedia; asset?: ArtifactAsset; url: string;
  save?: (item: SheetMedia) => Promise<boolean>; remove?: () => Promise<boolean>; close(): void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const source = useAssetSource(item.relationship === "attachment" ? "" : url);
  const [dest, setDest] = useState(address(item));
  const [error, setError] = useState("");
  useEffect(() => { dialog.current?.showModal(); }, []);
  const attachment = item.relationship === "attachment";
  const name = asset?.fileName ?? (attachment ? "附件" : "图片");
  const floating = item.relationship === "floatingImage";
  async function apply(convert: boolean) {
    if (!save) return;
    try {
      const point = parseCellRef(dest);
      const anchor = convert ? atCell(point, !floating) : move(item.anchor, point.row, point.column, false);
      if (point.row !== anchor.startRow || point.column !== anchor.startColumn) throw new Error("目标超出工作表范围");
      const relationship = convert ? (floating ? "cellImage" : "floatingImage") : item.relationship;
      if (await save({ ...item, anchor, relationship })) close();
      else setError("无法保存，请检查目标单元格是否已有图片或附件");
    } catch (e) { setError(e instanceof Error ? e.message : "请输入有效的单元格地址"); }
  }
  return <dialog ref={dialog} className="ss-media-dialog" aria-label={attachment ? "附件详情" : "图片预览"}
    onKeyDown={e => e.stopPropagation()} onClose={close}>
    <header><strong>{name}</strong><button aria-label="关闭预览" onClick={close}>×</button></header>
    {!attachment && <img src={source || undefined} alt={name} />}
    <p>{mediaLabels[item.relationship]} · {address(item)}{asset && " · " + asset.size.toLocaleString() + " 字节"}</p>
    {save && <form onSubmit={e => { e.preventDefault(); void apply(false); }}>
      <label>位置 <input value={dest} maxLength={12} onChange={e => setDest(e.target.value)} /></label>
      <button disabled={dest === address(item)} type="submit">移动</button>
      {!attachment && <button type="button" onClick={() => void apply(true)}>转为{floating ? "单元格图片" : "浮动图片"}</button>}
    </form>}
    {error && <p role="alert">{error}</p>}
    <footer>
      {remove && <button onClick={async () => { if (await remove()) close(); else setError("删除失败，请重试"); }}>删除{attachment ? "附件" : "图片"}</button>}
      {canDownload && <a download={name} href={url} onClick={event => {
        event.preventDefault();
        setError("");
        void downloadAuthenticatedFile(url, name).catch(reason => setError(reason instanceof Error ? reason.message : "下载失败，请重试"));
      }}>下载原文件</a>}
    </footer>
  </dialog>;
}

export function useGridMedia(id: string, sheetId: string, media: SheetMedia[], merged: GridRange[],
  geometry: Geometry, submit?: Session["submit"], revealFloating?: () => void,
  cellMenu?: (row: number, column: number, position: { x: number; y: number }) => void, canDownload = true) {
  const [selected, select] = useState<string>();
  const [context, setContext] = useState<MediaTarget>();
  useEffect(() => { select(undefined); setContext(undefined); }, [id, sheetId]);
  // Never carry a menu action across a remote move, deletion or replacement.
  const validTarget = context && media.some(item => sameMedia(item, context.item));
  useLayoutEffect(() => {
    if (context && !validTarget) setContext(undefined);
  }, [context, validTarget]);
  const openMenu = (item: SheetMedia): MediaContext => event => {
    event.stopPropagation();
    event.preventDefault();
    const trigger = event.currentTarget;
    const bounds = trigger.getBoundingClientRect();
    const point = "clientX" in event && (event.clientX || event.clientY)
      ? { x: event.clientX, y: event.clientY } : { x: bounds.left, y: bounds.bottom };
    setContext({ item, trigger, ...point });
  };
  const [assets, setAssets] = useState<Map<string, ArtifactAsset>>(new Map());
  const targets = useMemo(() => JSON.stringify(media.map(item => item.target)), [media]);
  useEffect(() => {
    let current = true;
    if (targets !== "[]") void api.listAssets(id).then(list => {
      if (current) setAssets(new Map(list.map(a => [a.assetId, a])));
    }).catch(() => { if (current) setAssets(new Map()); });
    return () => { current = false; };
  }, [id, targets]);
  const inline = useMemo(() => new Map(media.filter(m => m.relationship !== "floatingImage")
    .map(m => [m.anchor.startRow + ":" + m.anchor.startColumn, m])), [media]);
  function button(key: string, compact: boolean) {
    const item = inline.get(key);
    if (!item) return null;
    const file = item.relationship === "attachment";
    const name = assets.get(item.target)?.fileName ?? (file ? "附件" : "图片");
    return <button type="button" className={"ss-inline-media" + (compact ? " is-small" : "")} title={name}
      aria-label={(file ? "查看附件 " : "查看单元格图片 ") + address(item)}
      onPointerDown={e => e.stopPropagation()} onDoubleClick={e => e.stopPropagation()}
      aria-haspopup="menu" onContextMenu={openMenu(item)} onKeyDown={e => {
        e.stopPropagation();
        if (isContextKey(e)) openMenu(item)(e);
      }}
      onClick={() => select(item.id)}>
      {file ? <><svg viewBox="0 0 18 18" width="16" height="16" fill="none" stroke="currentColor" strokeWidth="1.5">
        <path d="M4 2h6l4 4v10H4zM10 2v5h4M6 10h6M6 13h4" /></svg>{!compact && <span>{name}</span>}</>
        : <InlineImage path={api.assetUrl(id, item.target)} name={name} />}
    </button>;
  }
  const save = submit && ((item: SheetMedia) => {
    if (item.relationship !== "floatingImage") {
      const { startRow: row, startColumn: column } = item.anchor;
      const point = mergedAnchor({ row, column }, merged);
      const other = inline.get(row + ":" + column);
      if (point.row !== row || point.column !== column || (other && other.id !== item.id)) return Promise.resolve(false);
    }
    return submit([upsertMediaCommand(sheetId, item)]).then(saved => {
      if (saved && item.relationship === "floatingImage") revealFloating?.();
      return saved;
    });
  });
  const floating = media.filter(m => m.relationship === "floatingImage").map(item =>
    <FloatingImage key={item.id} {...geometry} item={item} url={api.assetUrl(id, item.target)}
      name={assets.get(item.target)?.fileName ?? "图片"} show={() => select(item.id)} context={openMenu(item)}
      update={save && (anchor => void save({ ...item, anchor }))} />);
  const item = media.find(m => m.id === selected);
  const dialog = item && <MediaDialog canDownload={canDownload} key={item.id + address(item)} item={item} asset={assets.get(item.target)}
    save={save} remove={submit && (() => submit([deleteMediaCommand(sheetId, item.id)]))}
    url={api.assetUrl(id, item.target)} close={() => select(undefined)} />;
  const menu = context && validTarget && <MediaContextMenu target={context}
    copy={() => floatingCopy(context.item, media)} canDownload={canDownload}
    url={api.assetUrl(id, context.item.target)} name={assets.get(context.item.target)?.fileName}
    preview={() => select(context.item.id)} cellMenu={cellMenu} close={() => setContext(undefined)}
    save={save} remove={submit && (() => submit([deleteMediaCommand(sheetId, context.item.id)]))} />;
  return { button, floating, dialog, menu };
}

function InlineImage({path, name}: {path: string; name: string}) {
  const source = useAssetSource(path);
  return <img loading="lazy" alt={name} src={source || undefined} />;
}
