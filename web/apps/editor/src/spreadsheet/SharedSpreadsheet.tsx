import { FormulaTracePanel } from "./FormulaTracePanel.js";
import { useFormulaTrace } from "./formulaTrace.js";
import { sortDescription } from "./personalOrder.js";
import { SavedFilterViews } from "./SavedFilterViews.js";
import { SpreadsheetFindPanel, useSpreadsheetFind } from "./SpreadsheetFindPanel.js";
import { SpreadsheetPrint, usePrintShortcut } from "./SpreadsheetPrint.js";
import type { PrintSource } from "./spreadsheetPrintData.js";
import { nextSheetAccess, type SheetAccess } from "./sharedSheetAccess.js";
import { reconnectLifetime, type RosterDraft } from "./movedRosterDraft.js";
import { changedFilter, inferredFilter, useFilterView } from "./spreadsheetFilterView.js";
import { watchSpreadsheetAccess, watchSpreadsheetClaims } from "../runtime/fileAccessUpdates.js";
import { SpreadsheetPeople, useSpreadsheetPresence } from "./SpreadsheetPresence.js";
import { downloadAuthenticatedFile, useOptionalAuth } from "../auth/index.js";
import { useArtifactVisit } from "../hooks/useArtifactVisit.js";
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { mergedAnchor, selectionRange, type CellSelection } from "@open-office/spreadsheet-ui";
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
  const [session, setSession] = useState<SheetAccess>();
  const policy = session?.policy;
  const actor = useOptionalAuth()?.actor;
  const principal = actor && JSON.stringify([actor.tenantId, actor.userId]);
  const rosterDraft = useRef<RosterDraft | null>(null);
  useLayoutEffect(() => {
    const saved = rosterDraft.current;
    if (!saved) return;
    if (!principal || saved.principal !== principal || saved.id !== props.id || role !== "editor" ||
        (!policy && saved.disconnectedAt === undefined)) {
      rosterDraft.current = null;
    } else if (!policy) {
      const expiry = window.setTimeout(() => {
        if (rosterDraft.current === saved) rosterDraft.current = null;
      }, Math.max(0, saved.disconnectedAt! + reconnectLifetime - Date.now()));
      return () => window.clearTimeout(expiry);
    }
  }, [policy, role, props.id, principal]);
  const [checking, setChecking] = useState(false);
  const [error, setError] = useState("");
  useEffect(() => {
    let active = true, sequence = 0, known = -1, required = -1;
    let stopClaims: (() => void) | undefined;
    const read = async () => {
      if (!navigator.onLine) return;
      const n = ++sequence;
      try {
        const [permissions, access] = await Promise.all([api.spreadsheetProtections(props.id), api.documentAccess(props.id)]);
        if (!active || n !== sequence) return;
        if (permissions.version < Math.max(known, required)) {
          setSession(undefined); setError("权限已更改，正在重新核对…"); return;
        }
        known = permissions.version;
        if (access.role !== role) { rosterDraft.current = null; setSession(undefined); recheck(); return; }
        if (permissions.privateColumns?.some(c => c.assignedRows === undefined)) {
          stopClaims ??= watchSpreadsheetClaims(props.id, read);
        } else {
          stopClaims?.();
          stopClaims = undefined;
        }
        setSession(current => nextSheetAccess(current, permissions));
        setChecking(false);
        setError("");
      } catch (reason) {
        if (!active || n !== sequence) return;
        setSession(undefined); setError("无法确认访问权限，请联网重试。");
        if (reason instanceof ApiRequestError && [401, 403, 404].includes(reason.status)) {
          rosterDraft.current = null;
          recheck();
        }
      }
    };
    const stop = watchSpreadsheetAccess(props.id, notice => {
      if (notice.role !== role) {
        sequence++; rosterDraft.current = null; setSession(undefined); recheck(); return;
      }
      if (notice.protectionVersion <= Math.max(known, required)) return;
      required = notice.protectionVersion;
      setChecking(true);
      void read();
    });
    const offline = () => {
      sequence++;
      const saved = rosterDraft.current;
      if (saved && saved.disconnectedAt === undefined) {
        rosterDraft.current = { ...saved, disconnectedAt: Date.now() };
      }
      setSession(undefined);
      setError("网络已断开，请联网后重新核对表格权限。");
    };
    const visible = () => { if (!document.hidden) void read(); };
    let timer: number;
    const poll = async () => {
      if (navigator.onLine) await read();
      if (active) timer = window.setTimeout(poll, 5000);
    };
    void poll();
    window.addEventListener("focus", read);
    window.addEventListener("online", read);
    window.addEventListener("offline", offline);
    document.addEventListener("visibilitychange", visible);
    return () => {
      active = false; stop(); stopClaims?.(); clearTimeout(timer);
      window.removeEventListener("focus", read);
      window.removeEventListener("online", read);
      window.removeEventListener("offline", offline);
      document.removeEventListener("visibilitychange", visible);
    };
  }, [props.id, recheck, role]);
  if (!session || !policy) return <main className="viewer-error"><p role="status">{error || "正在确认表格权限…"}</p><button onClick={props.onBack}>返回文件列表</button></main>;
  return <div style={{ display: "contents" }} className={checking ? "ss-rechecking" : undefined}
    onKeyDownCapture={event => { if (checking) { event.preventDefault(); event.stopPropagation(); } }}
    onCopyCapture={event => { if (checking) event.preventDefault(); }}>
    {role === "editor" ? <SpreadsheetStudio rosterDraft={rosterDraft} key={JSON.stringify([principal, session.generation])} {...props} policy={policy} />
      : <SpreadsheetReader {...{ canComment, canCopy, recheck }} key={session.generation} {...props} policy={policy} />}
  </div>;
}

function SpreadsheetReader({ id, title, onBack, policy, canComment, canCopy, recheck }: Props & ViewerOptions & { policy: SpreadsheetPolicy }) {
  const session = useSpreadsheetSession(id, true, "", policy.version);
  useArtifactVisit(id, !!session.model);
  const sheet = session.model?.sheets.find(s => s.id === session.activeSheetId);
  const [dismissed, dismiss] = useState<string>();
  const smart = session.fullModel?.sheets.find(s => s.id === session.activeSheetId && s.metadata.smartTable);
  const [selection, setSelection] = useState<CellSelection | null>(null);
  const [located,setLocated]=useState<{sheetId:string; extras:PrintSource["areas"]}>();
  const extra=located && located.sheetId===session.activeSheetId ? located.extras : [];
  const select=(value:React.SetStateAction<CellSelection | null>)=>{setLocated(undefined);setSelection(value);};
  useLayoutEffect(()=>setLocated(undefined),[policy.version]);
  const full = session.fullModel?.sheets.find(s => s.id === session.activeSheetId);
  const allowPersonalSort=!policy.privateColumns?.length && !policy.rules.some(r=>r.defaultAccess==="hidden");
  const view = useFilterView(full, session.projectWindow, undefined,allowPersonalSort);
  const personalSort=view.own?.sort;
  useLayoutEffect(()=>{if (personalSort) setLocated(undefined);},[personalSort]);
  const traceAllowed=allowPersonalSort && !personalSort && !!session.fullModel && !session.loading;
  const trace=useFormulaTrace(session.offlineState.snapshot,JSON.stringify([id,policy.version]),traceAllowed);
  const selected=selectionRange(selection, session.bounds, sheet?.metadata.mergedRanges);
  const available = useMemo(() => view.spec ?? inferredFilter(full?.cells ?? [],
    selectionRange(selection, session.bounds, sheet?.metadata.mergedRanges)), [view.spec, full, selection, session.bounds, sheet]);
  const peers = useSpreadsheetPresence(id, session, policy, smart && dismissed !== smart.id
    ? null : personalSort && selected && selected.startRow!==selected.endRow ? null : selected, false);
  const reviews = useSpreadsheetReviews(id, session.activeSheetId, session.revision, canComment, recheck);
  const cell = sheet && selection?.kind === "cells" && mergedAnchor(selection.focus, sheet.metadata.mergedRanges);
  const tracePoint=sheet && {sheetId:sheet.id,row:selected?.startRow ?? 0,column:selected?.startColumn ?? 0};
  const start = cell && sheet && !privateColumn(policy, sheet.id, cell.column) && cellAccess(policy, sheet.id, cell.row, cell.column) === "edit"
    ? () => reviews.show({ kind: "new", point: { sheetId: sheet.id, row: cell.row, column: cell.column } })
    : undefined;
  const [destination, setDestination] = useState<ReviewCell | null>(null);
  const locate = (cell: ReviewCell) => {
    session.setActiveSheetId(cell.sheetId);
    select({ kind: "cells", anchor: cell, focus: cell });
    setDestination({ ...cell });
  };
  const locateTrace=(sheetId:string,area:import("@open-office/schema/artifact").GridRange)=>{
    const {rows,columns}=session.boundsFor(sheetId);
    if (area.startRow>=rows || area.startColumn>=columns) {
      session.reportError("引用位置在现有工作表之外。");
      return;
    }
    dismiss(sheetId);
    const anchor={row:area.startRow,column:area.startColumn};
    session.setActiveSheetId(sheetId);
    select({kind:"cells",anchor,focus:{row:Math.min(area.endRow,rows-1),column:Math.min(area.endColumn,columns-1)}});
    setDestination({sheetId,...anchor});
  };
  const [preview,setPreview] = useState<PrintSource>();
  const openPrint = () => {
    if (!canCopy || !sheet || !session.fullModel) return;
    const area = selected && (selection?.kind==='cells' ? view.order.displayRange(selected) : selected);
    setPreview({id, viewer:true, active:sheet.id, model:session.fullModel, project:session.projectWindow,
      policy, revision:session.revision, areas:area ? [area,...extra] : [], widths:{}, personal:view.personal, allowPersonalSort,
      zero:true, formulas:false, charts:true, images:true});
  };
  usePrintShortcut(openPrint);
  const find = useSpreadsheetFind(!!session.fullModel,true);
  const searchArea = selectionRange(selection,session.bounds,sheet?.metadata.mergedRanges);
  useEffect(() => {
    if (!canCopy || (preview && (preview.revision !== session.revision || preview.policy !== policy))) setPreview(undefined);
  },[canCopy,preview,session.revision,policy]);
  return <main className="ss" aria-label="只读表格">
    {smart && dismissed !== smart.id && <SmartTableDesk key={smart.id} bookId={id} sheet={smart} revision={session.revision}
      saving={false} error={session.error} editable={false} manage={false} submit={async()=>false} close={()=>dismiss(smart.id)} />}
    <header className="ss__header"><button className="ss__back" onClick={onBack}>‹ 所有文件</button>
      <strong>{title}</strong><span className="ss__permission">只读</span>
      {policy.privateColumns?.some(c => c.sheetId === sheet?.id && c.assignedRows) ? <span>按名单填写 · 只读成员不可查看数据行</span> : policy.privateColumns?.some(c => c.sheetId === sheet?.id && c.wholeRow) ? <span>整行隐私 · 仅本人填写行可见</span> : policy.privateColumns?.length ? <span>隐私列仅显示自己填写的内容</span> : policy.rules.some(r => r.defaultAccess === "hidden") && <span>斜线区域不可查看</span>}
      <span className="editor__spacer"/>
      <button className="ss__back" disabled={!sheet} onClick={()=>find.open("find")}>查找</button>
      {traceAllowed && tracePoint && <button className="ss__back" type="button" aria-pressed={!!trace.request}
        onClick={()=>trace.request ? trace.close():trace.start(tracePoint,false)}>公式追踪</button>}
      <button className="ss__back" disabled={!available} aria-pressed={!!view.own}
        title="筛选仅自己可见" onClick={() => view.update(view.own ? undefined : available)}>
        {view.own ? "退出个人筛选" : "个人筛选"}</button>
      {personalSort && <button type="button" className="ss__back" aria-label="清除个人排序"
        title={sortDescription(personalSort)+"。恢复原行序，保留个人筛选条件"}
        onClick={()=>view.own && view.update({range:view.own.range,columns:view.own.columns})}>
        {sortDescription(personalSort,true)} ×</button>}
      {canCopy && sheet && allowPersonalSort &&
        <SavedFilterViews key={sheet.id} id={id} sheetId={sheet.id} revision={session.revision} spec={view.spec} apply={view.update}/>}
      <SpreadsheetPeople peers={peers} sheets={session.model?.sheets ?? []} locate={grid => {
        const anchor = { row: grid.startRow, column: grid.startColumn };
        session.setActiveSheetId(grid.sheetId);
        select({ kind: "cells", anchor, focus: { row: grid.endRow, column: grid.endColumn } });
        setDestination({ sheetId: grid.sheetId, ...anchor });
        dismiss(grid.sheetId);
      }} />
      <button className="ss__back" onClick={() => reviews.show({ kind: "list" })}>批注列表</button>
      {canComment && <button className="ss__back" disabled={!start || reviews.busy} onClick={start}
        title={start ? "给选中单元格添加批注" : "请先选择未受保护的单元格"}>添加批注</button>}
      {canCopy && <button className="ss__back" disabled={!sheet} type="button" onClick={openPrint}>打印</button>}
      {canCopy && <button className="ss__back" type="button" onClick={() => {
        session.reportError(null);
        void downloadAuthenticatedFile(api.exportSpreadsheet(id, "xlsx"), (title || "表格") + ".xlsx")
          .catch(reason => session.reportError(reason instanceof Error ? reason.message : "下载失败，请重试。"));
      }}>下载 Excel</button>}
    </header>
    {find.tab && session.fullModel && sheet && <SpreadsheetFindPanel
      locator={{bounds:session.bounds,boundsFor:session.boundsFor,snapshot:session.offlineState.snapshot ?? undefined,focus:selection?.kind==="cells" ? selection.active ?? selection.anchor :
        {row:selected?.startRow ?? 0,column:selected?.startColumn ?? 0},apply:(sheetId,matches)=>{
        const [first,...extras]=matches;
        const anchor={row:first.startRow,column:first.startColumn};
        dismiss(sheetId);
        session.setActiveSheetId(sheetId);
        setSelection({kind:"cells",anchor,focus:{row:first.endRow,column:first.endColumn}});
        setLocated({sheetId,extras});
        setDestination({sheetId,...anchor});
      }}}
      sample={searchArea && !view.rows.has(searchArea.startRow) ? {row:searchArea.startRow,column:searchArea.startColumn} : undefined}
      tab={find.tab} open={find.open} highlight={find.highlight} onClose={find.onClose}
      model={session.fullModel} revision={session.revision} active={sheet.id} areas={searchArea ? [searchArea,...extra] : []}
      policy={policy} protection={policy} project={session.projectWindow} personal={view.personal}
      zero onSelect={point=>{dismiss(point.sheetId); locate(point);}}/>}
    {canCopy && preview && <SpreadsheetPrint source={preview} grid close={()=>setPreview(undefined)} />}
    {view.error && <p role="alert">{view.error}</p>}
    {session.error && <p role="alert">{session.error}</p>}
    <div className="ss__workspace-shell"><div className="ss__workspace">{sheet && <SpreadsheetGrid dateSystem={session.model?.metadata.dateSystem} canDownloadMedia={canCopy} id={id} sheetId={sheet.id} sheet={sheet}
      fullSheetCells={full?.cells} filterView={{ ...view, personal: true, canShare: false }}
      onPersonalSort={!allowPersonalSort ? undefined : (column,sort,predicate)=>{
        if (!view.spec || view.sortIssue) return;
        select(null);
        view.sortBy(column,sort,predicate);
      }}
      onApplyColumnFilter={(column, predicate) => { if (view.spec) view.update(changedFilter(view.spec, column, predicate)); }}
      peers={peers} traceArrows={trace.arrows} onTraceArrow={a=>trace.follow(a,sheet.id,locateTrace)} search={find.matches} renderBounds={session.bounds} revision={session.revision} projectWindow={session.projectWindow} selection={selection} extraRanges={extra}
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
      wholeRowPrivacy={policy.privateColumns?.some(c => c.sheetId === sheet.id && c.wholeRow)}
      privateColumns={policy.privateColumns?.filter(c => c.sheetId === sheet.id).map(c => c.column)}
      accessAt={(row, col) => cellAccess(policy, sheet.id, row, col)}
      editing={null} canEdit={false} onSelect={(row, column, extend) => {
        const focus = { row, column };
        select(old => ({ kind: "cells", anchor: extend && old?.kind === "cells" ? old.anchor : focus, focus }));
      }} onSelectRow={row => select({ kind: "row", row })} onSelectColumn={column => select({ kind: "column", column })}
      onSelectAll={() => select({ kind: "all" })} onActivate={() => {}} onEditCancel={() => {}} onEditCommit={() => {}} />}</div>
      {trace.request && session.fullModel && tracePoint && <FormulaTracePanel
        key={JSON.stringify([trace.request.root,trace.request.downstream])}
        trace={trace} book={session.fullModel} active={tracePoint} disabled={false}
        locate={locateTrace}/>}
      <SpreadsheetReviews reviews={reviews} sheets={session.model?.sheets ?? []} policy={policy}
        revision={session.revision} synced start={start} locate={locate} />
    </div>
    <footer className="ss__sheetbar">{session.model?.sheets.map(s => <button key={s.id}
      className={`ss__sheet-tab${s.id === sheet?.id ? " is-active" : ""}`}
      onClick={() => { select(null); dismiss(undefined); session.setActiveSheetId(s.id); }}>{s.name}</button>)}
      {smart && <button className="ss__smart" onClick={()=>dismiss(undefined)}>打开智能表</button>}</footer>
  </main>;
}
