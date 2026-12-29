import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { useEffect, useState } from "react";
import { mergedAnchor, type CellSelection } from "@open-office/spreadsheet-ui";
import { api, ApiRequestError, type SpreadsheetPolicy } from "../api.js";
import { SmartTableDesk } from "./SmartTableDesk.js";
import { SpreadsheetStudio } from "./SpreadsheetStudio.js";
import { SpreadsheetReviews, useSpreadsheetReviews, type ReviewCell } from "./SpreadsheetReviews.js";
import { SpreadsheetGrid } from "./SpreadsheetGrid.js";
import { cellAccess, privateColumn } from "./SpreadsheetProtection.js";
import { useSpreadsheetSession } from "./useSpreadsheetSession.js";

type Props = { id: string; title: string; onBack(): void };
type ViewerOptions = { canComment: boolean; canCopy: boolean; recheck(): void };
export function SharedSpreadsheet({ role, recheck, canComment, canCopy, ...props }: Props & ViewerOptions & { role: "viewer" | "editor" }) {
  const [policy, setPolicy] = useState<SpreadsheetPolicy>();
  const [error, setError] = useState("");
  useEffect(() => {
    let active = true, sequence = 0;
    const read = async () => {
      const n = ++sequence;
      try {
        const [permissions, access] = await Promise.all([api.spreadsheetProtections(props.id), api.documentAccess(props.id)]);
        if (!active || n !== sequence) return;
        if (access.role !== role) { setPolicy(undefined); recheck(); return; }
        // Effective merge coverage can change even if no owner edited the protection rules.
        setPolicy(current => current?.version === permissions.version &&
          current.collectionSheetId === permissions.collectionSheetId &&
          JSON.stringify(current.rules) === JSON.stringify(permissions.rules) &&
          JSON.stringify(current.privateColumns) === JSON.stringify(permissions.privateColumns) ? current : permissions);
        setError("");
      } catch (reason) {
        if (!active || n !== sequence) return;
        setPolicy(undefined); setError("无法确认访问权限，请联网重试。");
        if (reason instanceof ApiRequestError && [401, 403, 404].includes(reason.status)) recheck();
      }
    };
    void read();
    const timer = window.setInterval(read, 5000);
    window.addEventListener("focus", read); window.addEventListener("online", read);
    return () => { active = false; clearInterval(timer); window.removeEventListener("focus", read); window.removeEventListener("online", read); };
  }, [props.id, recheck, role]);
  if (!policy) return <main className="viewer-error"><p role="status">{error || "正在确认表格权限…"}</p><button onClick={props.onBack}>返回文件列表</button></main>;
  return role === "editor" ? <SpreadsheetStudio key={policy.version} {...props} policy={policy} />
    : <SpreadsheetReader {...{ canComment, canCopy, recheck }} key={policy.version} {...props} policy={policy} />;
}

function SpreadsheetReader({ id, title, onBack, policy, canComment, canCopy, recheck }: Props & ViewerOptions & { policy: SpreadsheetPolicy }) {
  const session = useSpreadsheetSession(id, true);
  useArtifactVisit(id, !!session.model);
  const sheet = session.model?.sheets.find(s => s.id === session.activeSheetId);
  const [dismissed, dismiss] = useState<string>();
  const smart = session.fullModel?.sheets.find(s => s.id === session.activeSheetId && s.metadata.smartTable);
  const [selection, select] = useState<CellSelection | null>(null);
  const reviews = useSpreadsheetReviews(id, session.activeSheetId, canComment, recheck);
  const cell = sheet && selection?.kind === "cells" && mergedAnchor(selection.focus, sheet.metadata.mergedRanges);
  const start = cell && sheet && !privateColumn(policy, sheet.id, cell.column) && cellAccess(policy, sheet.id, cell.row, cell.column) === "edit"
    ? () => reviews.show({ kind: "new", point: { sheetId: sheet.id, row: cell.row, column: cell.column } })
    : undefined;
  const [destination, setDestination] = useState<ReviewCell | null>(null);
  const locate = (cell: ReviewCell) => {
    session.setActiveSheetId(cell.sheetId);
    select({ kind: "cells", anchor: cell, focus: cell });
    setDestination({ ...cell });
  };
  return <main className="ss" aria-label="只读表格">
    {smart && dismissed !== smart.id && <SmartTableDesk key={smart.id} bookId={id} sheet={smart} revision={session.revision}
      saving={false} error={session.error} editable={false} manage={false} submit={async()=>false} close={()=>dismiss(smart.id)} />}
    <header className="ss__header"><button className="ss__back" onClick={onBack}>‹ 所有文件</button>
      <strong>{title}</strong><span className="ss__permission">只读</span>
      {policy.privateColumns?.length ? <span>隐私列仅显示自己填写的内容</span> : policy.rules.some(r => r.defaultAccess === "hidden") && <span>斜线区域不可查看</span>}
      <span className="editor__spacer"/>
      <button className="ss__back" onClick={() => reviews.show({ kind: "list" })}>批注列表</button>
      {canComment && <button className="ss__back" disabled={!start || reviews.busy} onClick={start}
        title={start ? "给选中单元格添加批注" : "请先选择未受保护的单元格"}>添加批注</button>}
      {canCopy && <a href={`/api/artifacts/${encodeURIComponent(id)}/export/xlsx`} download>下载 Excel</a>}
    </header>
    {session.error && <p role="alert">{session.error}</p>}
    <div className="ss__workspace-shell"><div className="ss__workspace">{sheet && <SpreadsheetGrid canDownloadMedia={canCopy} id={id} sheetId={sheet.id} sheet={sheet}
      renderBounds={session.bounds} revision={session.revision} projectWindow={session.projectWindow} selection={selection}
      revealCell={destination?.sheetId === sheet.id ? destination : null} reviewMarkers={reviews.markers}
      linkSheets={session.model?.sheets}
      onFollowLink={({ sheetId, range }) => {
        const target = session.model?.sheets.find(s => s.id === sheetId);
        if (!target) return;
        const anchor = mergedAnchor({ row: range.startRow, column: range.startColumn }, target.metadata.mergedRanges);
        session.setActiveSheetId(sheetId);
        select({ kind: "cells", anchor, focus: { row: range.endRow, column: range.endColumn } });
        setDestination({ sheetId, ...anchor });
      }}
      onReview={(threadId, row, column) => {
        locate({ sheetId: sheet.id, row, column });
        reviews.show({ kind: "thread", id: threadId });
      }}
      privateColumns={policy.privateColumns?.filter(c => c.sheetId === sheet.id).map(c => c.column)}
      accessAt={(row, col) => cellAccess(policy, sheet.id, row, col)}
      editing={null} canEdit={false} onSelect={(row, column, extend) => {
        const focus = { row, column };
        select(old => ({ kind: "cells", anchor: extend && old?.kind === "cells" ? old.anchor : focus, focus }));
      }} onSelectRow={row => select({ kind: "row", row })} onSelectColumn={column => select({ kind: "column", column })}
      onSelectAll={() => select({ kind: "all" })} onActivate={() => {}} onEditCancel={() => {}} onEditCommit={() => {}} />}</div>
      <SpreadsheetReviews reviews={reviews} sheets={session.model?.sheets ?? []} policy={policy}
        revision={session.revision} synced start={start} locate={locate} />
    </div>
    <footer className="ss__sheetbar">{session.model?.sheets.map(s => <button key={s.id}
      className={`ss__sheet-tab${s.id === sheet?.id ? " is-active" : ""}`}
      onClick={() => { select(null); dismiss(undefined); session.setActiveSheetId(s.id); }}>{s.name}</button>)}
      {smart && <button className="ss__smart" onClick={()=>dismiss(undefined)}>打开智能表</button>}</footer>
  </main>;
}
