import { useEffect, useMemo, useRef, useState } from "react";
import { rangeRef } from "@open-office/spreadsheet-ui";
import type { GridRange, SheetModel } from "@open-office/schema/artifact";
import type { SpreadsheetParticipant, SpreadsheetPresenceGrid, SpreadsheetPresenceUpdate } from "@open-office/schema/api";
import { getCurrentActorId } from "../auth/index.js";
import { api, type SpreadsheetPolicy } from "../api.js";
import type { useSpreadsheetSession } from "./useSpreadsheetSession.js";
import { rangeVisible } from "./SpreadsheetProtection.js";
import "./spreadsheet-presence.css";

type Session = ReturnType<typeof useSpreadsheetSession>;
const colors = ["#2265ba", "#a74275", "#008170", "#7847bd", "#b15418", "#106f91"];
export function memberColor(actor: string) {
  let index = 0;
  for (const character of actor) index = (index * 31 + character.codePointAt(0)!) % colors.length;
  return colors[index];
}

// Send only committed coordinates. Serialize writes so a slow mouse-down
// request never replaces a later selection. Page closure is also covered by TTL.
export function useSpreadsheetPresence(id: string, session: Session, policy: SpreadsheetPolicy | undefined,
  range: GridRange | null, editing: boolean) {
  const { activeSheetId: sheetId, revision, offlineState, presence } = session;
  const sessionId = useMemo(() => crypto.randomUUID?.() ??
    Array.from(crypto.getRandomValues(new Uint8Array(16)), byte => byte.toString(16).padStart(2, "0")).join(""), [id]);
  const online = !offlineState.offline && !offlineState.pendingCount && !offlineState.conflicts &&
    revision === offlineState.committedSnapshot?.artifact.revision;
  const grid = sheetId && range && rangeVisible(policy, sheetId, range) ? { ...range, sheetId, editing } : undefined;
  const latest = useRef<SpreadsheetPresenceUpdate | null>(null);
  const schedule = useRef<() => void>();
  useEffect(() => {
    let disposed = false, suspended = false, sending = false, queued = false, published = false;
    let timer: number | undefined;
    const leave = () => {
      if (!published) return;
      published = false;
      void api.updateSpreadsheetPresence(id, sessionId, null).catch(() => {});
    };
    const publish = async () => {
      if (disposed) return;
      if (sending) { queued = true; return; }
      const update = latest.current;
      if (!update || suspended || document.hidden || !navigator.onLine) { leave(); return; }
      sending = true;
      published = true;
      try { await api.updateSpreadsheetPresence(id, sessionId, update); }
      catch { /* Revision and permission refreshes are handled by the session. */ }
      finally {
        sending = false;
        if (disposed || suspended || document.hidden) { queued = false; published = true; leave(); }
        else if (queued) { queued = false; void publish(); }
      }
    };
    const flush = () => { window.clearTimeout(timer); void publish(); };
    schedule.current = () => {
      window.clearTimeout(timer);
      timer = window.setTimeout(flush, 110);
    };
    const onPageHide = () => {
      suspended = true;
      leave();
    };
    const onPageShow = () => { suspended = false; flush(); };
    const heartbeat = window.setInterval(flush, 10000);
    document.addEventListener("visibilitychange", flush);
    window.addEventListener("online", flush);
    window.addEventListener("pageshow", onPageShow);
    window.addEventListener("pagehide", onPageHide);
    return () => {
      disposed = true;
      window.clearTimeout(timer);
      window.clearInterval(heartbeat);
      document.removeEventListener("visibilitychange", flush);
      window.removeEventListener("online", flush);
      window.removeEventListener("pageshow", onPageShow);
      window.removeEventListener("pagehide", onPageHide);
      if (!sending) leave();
    };
  }, [id, sessionId]);
  useEffect(() => {
    latest.current = online ? { revision, grid } : null;
    schedule.current?.();
  }, [sessionId, online, revision, policy?.version, grid?.sheetId, grid?.startRow, grid?.endRow,
    grid?.startColumn, grid?.endColumn, grid?.editing]);
  const actorId = getCurrentActorId();
  return useMemo(() => {
    if (!online || !presence) return [];
    // One entry per account. Prefer an editing session over an idle tab.
    const peers = new Map<string, SpreadsheetParticipant>();
    for (const p of presence.participants) {
      if (p.revision !== revision || p.actorId === actorId || p.sessionId === sessionId) continue;
      if (p.grid && (!rangeVisible(policy, p.grid.sheetId, p.grid) ||
        !session.model?.sheets.some(sheet => sheet.id === p.grid?.sheetId))) continue;
      const prior = peers.get(p.actorId);
      if (!prior || p.grid?.editing || !prior.grid) peers.set(p.actorId, p);
    }
    return [...peers.values()];
  }, [online, presence, actorId, sessionId, revision, policy, session.model]);
}

function Avatar({ peer }: { peer: SpreadsheetParticipant }) {
  return <span className="ss-people__avatar" style={{ background: memberColor(peer.actorId) }} aria-hidden="true">
    {Array.from(peer.displayName || peer.actorId)[0]}</span>;
}

export function SpreadsheetPeople({ peers, sheets, locate, editing }: {
  peers: readonly SpreadsheetParticipant[]; sheets: readonly SheetModel[];
  locate(grid: SpreadsheetPresenceGrid): void; editing?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const root = useRef<HTMLDivElement>(null);
  useEffect(() => {
    if (!open) return;
    const outside = (event: PointerEvent) => { if (!root.current?.contains(event.target as Node)) setOpen(false); };
    document.addEventListener("pointerdown", outside);
    return () => document.removeEventListener("pointerdown", outside);
  }, [open]);
  if (!peers.length) return null;
  return <div ref={root} className="ss-people" onKeyDown={event => {
    event.stopPropagation();
    if (event.key === "Escape") { setOpen(false); root.current?.querySelector("button")?.focus(); }
  }} onBlur={event => { if (!event.currentTarget.contains(event.relatedTarget)) setOpen(false); }}>
    <button className="ss-people__toggle" type="button" aria-label="在线协作者" aria-expanded={open}
      title={peers.map(p => p.displayName).join("、")} onMouseDown={e => { if (editing) e.preventDefault(); }}
      onClick={() => setOpen(value => !value)}>
      {peers.slice(0, 3).map(peer => <Avatar peer={peer} key={peer.actorId} />)}
      <span>{peers.length + 1} 人在线</span>
    </button>
    {open && <section className="ss-people__list" aria-label="在线协作者">
      <strong>其他在线成员 · {peers.length}</strong>
      {peers.map(peer => {
        const { grid } = peer;
        const sheet = grid && sheets.find(s => s.id === grid.sheetId);
        return <button type="button" key={peer.actorId} disabled={!grid || editing}
          onClick={() => { if (grid) locate(grid); setOpen(false); }}>
          <Avatar peer={peer} />
          <span><b>{peer.displayName || peer.actorId}</b>
            <small>{sheet && grid ? sheet.name + "!" + rangeRef(grid) : "在线"}</small></span>
          {grid && <em>{grid.editing ? "编辑中" : "查看中"}</em>}
        </button>;
      })}
      {editing && <small>请先完成当前输入，再跳转到成员选区。</small>}
    </section>}
  </div>;
}
