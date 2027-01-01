import { useEffect, useMemo, useRef, useState } from "react";
import type { SheetModel } from "@open-office/schema/artifact";
import { loadArtifactEngine } from "@open-office/artifact-engine";
import { privacyIssues, type RowFormulaCheck } from "./privacyReadiness.js";
import { columnToLetters, rangeRef } from "@open-office/spreadsheet-ui";
import { api, ApiRequestError, type SpreadsheetPolicy, type RowAssignment } from "../api.js";
import { watchSpreadsheetAccess } from "../runtime/fileAccessUpdates.js";
import { RowInputFields, inputDraft } from "./RowInputFields.js";
import { inputSummary, parseInputColumns } from "./rowInputs.js";
import { PrivacyMasks } from "./PrivacyMasks.js";
import { SpreadsheetRoster } from "./SpreadsheetRoster.js";
import { privateColumn } from "./SpreadsheetProtection.js";

export function useOwnerProtection(id: string, owner: boolean) {
  const [current, set] = useState<SpreadsheetPolicy>();
  const version = useRef<number>();
  version.current = current?.version;
  useEffect(() => {
    if (!owner) return;
    let active = true;
    const refresh = async () => {
      try {
        const data = await api.spreadsheetProtections(id);
        if (active) set(previous => previous && (previous.version > data.version || (previous.version === data.version && previous.collectionSheetId === data.collectionSheetId)) ? previous : data);
      } catch { /* Keep the last known restrictions. Opening a dialog checks the latest policy. */ }
    };
    const stop = watchSpreadsheetAccess(id, notice => {
      if (notice.role === "owner" && notice.protectionVersion > (version.current ?? -1)) void refresh();
    });
    void refresh();
    window.addEventListener("focus", refresh);
    const timer = window.setInterval(refresh, 10000);
    return () => { active = false; stop(); window.removeEventListener("focus", refresh); clearInterval(timer); };
  }, [id, owner]);
  return [current, set] as const;
}

export interface PrivacyTarget { row: number; rows: number; columns: number; sheetId: string; name: string; column: number; expectedRevision: number }
export function SpreadsheetPrivacy({ id, target, sheet, revision, locate, close, saved }: {
  sheet?: SheetModel; revision:number; locate(point:{sheetId:string;row:number;column:number}):void;
  id: string; target: PrivacyTarget; close(): void; saved(data: SpreadsheetPolicy, message: string): void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [policy, set] = useState<SpreadsheetPolicy>();
  const [busy, pending] = useState(false);
  const [error, showError] = useState("");
  const { sheetId, column, name, expectedRevision } = target;
  const [scope, setScope] = useState<"column" | "first" | "roster">("column");
  const [masking, setMasking] = useState(false);
  const [editingInputs, setEditingInputs] = useState(false);
  const [inputs, setInputs] = useState(() => inputDraft());
  const [closing, setClosing] = useState(false);
  const [assignments, setAssignments] = useState<RowAssignment[]>();
  const [header, setHeader] = useState(false);
  const current = privateColumn(policy, sheetId, column);
  const managed = policy?.collectionSheetId === sheetId;
  const roster = !closing && (current ? !!current.assignments : scope === "roster");
  const wholeRow = Boolean(current?.wholeRow || scope !== "column" || managed);
  const enabled = Boolean(current);
  const stale = revision!==expectedRevision || !sheet || sheet.id!==sheetId;
  const [check, setCheck] = useState<RowFormulaCheck>();
  const [unavailable, setUnavailable] = useState(false);
  const needsCheck = useMemo(()=>!!policy && !enabled && !stale && wholeRow && sheet?.cells.some(c=>c.formula!=null),
    [policy,enabled,stale,wholeRow,sheet]);
  useEffect(()=>{
    if (!needsCheck || check) return;
    let active=true;
    setUnavailable(false);
    void loadArtifactEngine().then(engine=>{
      if (active) setCheck(()=>engine.privateRowFormula);
    }).catch(()=>{ if (active) setUnavailable(true); });
    return ()=>{active=false;};
  },[needsCheck,check]);
  const checking=!!needsCheck && !check;
  const issues = useMemo(()=>!policy || enabled || stale || !sheet || checking ? [] : privacyIssues(sheet,column,wholeRow,check),
    [policy,enabled,stale,sheet,column,wholeRow,checking,check]);
  const showInputs = !managed && wholeRow && (!enabled || editingInputs);
  const columns = useMemo(() => showInputs && inputs.limited ? parseInputColumns(inputs.text, target.columns) : [],
    [showInputs, inputs.limited, inputs.text, target.columns]);
  const blocked = stale || checking || issues.length>0;
  const managing = enabled && wholeRow && !managed && !closing;
  const savingRoster = roster && !editingInputs;
  const canSubmit = !blocked && !!columns && (!savingRoster || !!assignments) && (!managing || roster || editingInputs);
  const label = wholeRow ? "整行隐私" : columnToLetters(column) + " 列";
  const otherColumns = policy?.privateColumns?.some(c => c.sheetId === sheetId && !c.wholeRow);
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    let active = true;
    api.spreadsheetProtections(id).then(data => { if (active) set(data); })
      .catch(() => { if (active) showError("无法读取隐私设置，请联网后重试。"); });
    return () => { active = false; dialog.close(); };
  }, [id]);
  async function save() {
    if (!policy || busy || !canSubmit || !columns) return;
    pending(true);
    try {
      const next = await api.spreadsheetProtections(id, { sheetId, column, expectedRevision, expectedVersion: policy.version, enabled: !enabled || roster || editingInputs,
        ...(showInputs && (inputs.limited || editingInputs) ? { inputPolicy: { allColumns: !inputs.limited, columns, paused: inputs.paused } } : {}),
        ...(wholeRow ? { wholeRow, publicHeader: current?.publicHeader ?? (header || managed) } : {}), ...(savingRoster ? { assignments } : {}) });
      saved(next, editingInputs ? (inputs.paused ? "已暂停填写" : "已更新填写范围") : roster ? "已按名单锁定整行" : label + (enabled ? "已关闭隐私填写" : "已开启隐私填写"));
    } catch (reason) {
      showError(reason instanceof ApiRequestError && reason.status === 409
        ? "工作簿或权限已更新，请关闭后重新打开确认。" : reason instanceof Error ? reason.message : "保存失败，请重试。");
      pending(false);
    }
  }
  return <dialog ref={ref} className="ss-privacy" aria-label="隐私填写" onKeyDown={e => e.stopPropagation()}
    onCancel={e => { e.preventDefault(); if (!busy) close(); }}>
    {masking && policy && current ? <PrivacyMasks id={id} target={target} managed={managed} version={policy.version} current={current}
      back={() => setMasking(false)} saved={saved} busy={busy} pending={pending} /> : <form onSubmit={event => { event.preventDefault(); void save(); }}>
      <h2>隐私填写</h2>
      <strong>{name} · {label}</strong>
      {current && !closing && !editingInputs && <div className="ss-privacy__summary">
        <span>{current.maskRules?.length ? `已设置 ${current.maskRules.length} 列尾号显示` : "其他成员无法查看完整内容"}</span>
        <button type="button" disabled={busy} onClick={() => setMasking(true)}>设置脱敏显示</button>
      </div>}
      {current && managing && !editingInputs && <div className="ss-privacy__summary">
        <span>{inputSummary(current.inputPolicy)}</span>
        <button type="button" disabled={busy} onClick={() => {
          setInputs(inputDraft(current.inputPolicy));
          setEditingInputs(true);
        }}>设置填写范围</button>
      </div>}
      {policy && !enabled && !managed && <fieldset disabled={busy}>
        <legend>保护范围</legend>
        <label><input type="radio" name="scope" checked={scope === "column"} onChange={() => setScope("column")} />仅当前列</label>
        <label><input type="radio" name="scope" checked={scope === "first"} disabled={otherColumns}
          onChange={() => setScope("first")} />按填写者锁定整行</label>
        <label><input type="radio" name="scope" checked={scope === "roster"} disabled={otherColumns}
          onChange={() => setScope("roster")} />按名单分配整行</label>
        {wholeRow && <label><input type="checkbox" checked={header} onChange={e => { setAssignments(undefined); setHeader(e.target.checked); }} />首行是公开表头，协作者只读</label>}
        {otherColumns && <p>本工作表已有隐私列，不能同时开启整行隐私。</p>}
      </fieldset>}
      {policy && showInputs && <RowInputFields draft={inputs} change={setInputs} invalid={!columns} busy={busy} editing={editingInputs} />}
      {stale && <p role="alert">工作表已更新，请关闭后重新打开，核对保护范围。</p>}
      {checking && (unavailable ? <p role="alert">无法检查公式，请刷新表格后重试。</p> : <p role="status">正在检查公式引用…</p>)}
      {policy && !enabled && wholeRow && !managed && <p>支持同行公式，如在 D2 输入 =SUM(B2:C2)。不能引用自身、其他行、工作表或文件。已有公式的行也算已有内容。</p>}
      {issues.length>0 && <section className="ss-privacy__issues" aria-label="保护范围检查">
        <p role="alert">开启前请先处理{wholeRow ? "整张工作表" : "当前列"}中的以下内容。定位只会关闭面板并选中首处位置。</p>
        {issues.map(({kind,count,first})=><div key={kind}>
          <span>{kind==="公式" && wholeRow ? "不支持的公式" : kind} · {count} 处</span>
          <button type="button" disabled={busy} onClick={()=>{
            close();
            locate({sheetId,row:first.startRow,column:first.startColumn});
          }}>定位 {rangeRef(first)}</button>
        </div>)}
        {issues.some(i=>i.kind==="公式") && <p>如需保留计算结果，请先备份原表，复制公式所在的单元格，再选择“仅粘贴值”。</p>}
      </section>}
      {policy && !blocked && !editingInputs && (roster ? <>
        {sheet && <SpreadsheetRoster id={id} rows={target.rows} row={target.row}
          width={target.columns} sheet={sheet} inputs={current?.inputPolicy}
          locate={(row, column) => { close(); locate({sheetId, row, column}); }}
          header={current?.publicHeader ?? header} initial={current?.assignments} busy={busy} onChange={setAssignments} />}
        <p>所有者可以插入整行、整列，名单随原记录移动。已分配的行不能直接删除。已有区域保护仍生效。</p>
      </> : managing ? <p>已按填写者锁定整行，关闭隐私填写会取消原有行归属。</p> : enabled ? <>
        <p>关闭后，其他成员将能按现有表格权限查看{wholeRow ? "所有行" : "本列内容"}。请先确认其中没有需要保密的信息。</p>
        {!managed && <p>再次开启时，原有填写者将失去对已有内容的访问权。</p>}
      </> : wholeRow ? <>
        {managed ? <p>按答卷的提交账号识别本人。协作者只能查看表头和自己的答卷，文件所有者可查看全部。改答请使用收集链接。</p>
          : <><p>首位在空行填写内容的成员获得该行填写权。其他协作者看不到该行内容，也不能向空白列补写。清空后仍保留归属。</p>
          <p>文件所有者可查看和修改所有行。{header ? "除公开表头外，" : ""}开启前已有内容的行仅所有者可见。</p></>}
        <p>{managed ? "收集结果表由收集表管理。" : "所有者可插入整行整列，已认领的行不能直接删除。"}</p>
      </> : <>
        <p>开启后，每个单元格的内容仅填写者和文件所有者可见。其他编辑者可以填写空白单元格。</p>
        <p>本列已有内容仅所有者可见。插入行列时，权限随原单元格移动。不能直接删除隐私列。</p>
      </>)}
      {policy && (!enabled || savingRoster) && <p>隐私填写期间不能排序、撤销、恢复版本或转交所有权。开启后不再自动保存离线副本，关闭页面前请完成同步。</p>}
      {policy && <p>{policy.storageEncrypted === true
        ? "服务端数据库和文件已加密存储。下载和离线副本需另行保护。"
        : policy.storageEncrypted === false
          ? "当前服务未启用存储加密。隐私填写仅限制成员查看和编辑。"
          : "当前服务未报告存储加密状态。"}</p>}
      {error && <p role="alert">{error}</p>}
      <footer><button type="button" disabled={busy} onClick={close}>取消</button>
        {editingInputs && <button type="button" disabled={busy} onClick={() => setEditingInputs(false)}>返回</button>}
        {managing && !editingInputs && <button type="button" disabled={busy} onClick={() => setClosing(true)}>关闭整行隐私</button>}
        {policy && (!managing || roster || editingInputs) && <button type="submit" disabled={busy || !!error || !canSubmit}>{editingInputs ? "保存填写范围" : roster && enabled ? "保存名单" : enabled ? "确认关闭" : "开启隐私填写"}</button>}</footer>
    </form>}
  </dialog>;
}
