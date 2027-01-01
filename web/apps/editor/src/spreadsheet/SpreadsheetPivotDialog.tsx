import { DEFAULT_ROWS, DEFAULT_COLUMNS } from "./sheetDimensions.js";
import { useEffect, useMemo, useRef, useState } from "react";
import { previewPivot, type PivotPreview } from "@open-office/artifact-engine";
import type { GridRange, PivotFields, SpreadsheetPivot } from "@open-office/schema/artifact";
import { PivotFilterDialog, pivotFilterCaption } from "./PivotFilterDialog.js";
import { PivotDisplay, swapBase, missingBase } from "./PivotDisplay.js";
import { modes, PivotExtraFields } from "./PivotExtraFields.js";
import { SpreadsheetGrid } from "./SpreadsheetGrid.js";
import { type CellSelection, selectionRange, cellRef, columnToLetters, formatDisplayValue, createSheetCommand, detachPivotCommand, rangeRef, upsertPivotCommand } from "@open-office/spreadsheet-ui";
import type { useSpreadsheetSession } from "./useSpreadsheetSession.js";
import { compatibleFields, pivotAddress, placementError } from "./pivotEngine.js";

type Props = {
  session: ReturnType<typeof useSpreadsheetSession>;
  range: GridRange;
  existing?: SpreadsheetPivot;
  startWithFilter?: boolean;
  onClose(): void;
  onSaved(sheet: string, row: number, column: number, message: string): void;
};

const roles = { rowField: "行字段", columnField: "列字段", valueField: "值字段", filterField: "筛选字段" } as const;
type Role = keyof typeof roles;
const captions = { rowLabel: "行名称", columnLabel: "列名称", valueLabel: "值名称" } as const;

export function SpreadsheetPivotDialog({ session, range, existing, startWithFilter, onClose, onSaved }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [opening] = useState(() => ({
    sheetId: session.activeSheetId!, snapshot: session.offlineState.snapshot!, model: session.fullModel!, existing,
  }));
  const { sheetId, snapshot, model, existing: pivot } = opening;
  const owner = model.sheets.find(s => s.id === sheetId)!;
  const [sourceId, setSourceId] = useState(pivot?.source.sheetId ?? sheetId);
  const [address, setAddress] = useState(rangeRef(pivot?.source.range ?? range));
  const [destination, setDestination] = useState(pivot ? "current" : "new");
  const [position, setPosition] = useState(pivot ? cellRef(pivot.output.startRow, pivot.output.startColumn) : "A1");
  const [picking, setPicking] = useState<"source" | "position" | null>(null);
  const [picked, setPicked] = useState<CellSelection | null>(null);
  const [config, setConfig] = useState(pivot?.fields);
  const [issue, setIssue] = useState("");
  const [failed, setFailed] = useState("");
  const [saving, setSaving] = useState(false);
  const [filterOpen, setFilterOpen] = useState<false | "direct" | "settings">(startWithFilter && existing?.fields.filterField != null ? "direct" : false);
  const source = useMemo(() => {
    const r = pivotAddress(address);
    return r && { sheetId: sourceId, range: r };
  }, [address, sourceId]);
  // An input change invalidates the old preview in this render, before the
  // debounced calculation starts. Keep fields editable while it runs.
  const [preview, setPreview] = useState<{ source: typeof source; config: typeof config; view: PivotPreview }>();
  const view = preview?.view;
  const pending = !preview || preview.config !== config || preview.source !== source;
  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);
  useEffect(() => {
    setFailed("");
    setIssue("");
    if (!source) { setIssue("请输入有效的数据范围，例如 A1:D20"); return; }
    const current = compatibleFields(config, source.range);
    if (current && missingBase(current)) { setIssue("分组已更改，请重新选择基准字段"); return; }
    let live = true;
    const timer = setTimeout(() => {
      void previewPivot(snapshot, source, current).then(next => {
        if (!live) return;
        setPreview({ source, config, view: next });
      }, e => { if (live) setIssue(String(e)); });
    }, 60);
    return () => { live = false; clearTimeout(timer); };
  }, [config, source, snapshot]);

  const stale = session.revision !== snapshot.artifact.revision;
  const fields = (source && compatibleFields(config, source.range)) || view?.fields;
  const start = pivotAddress(position, true);
  const output = view?.rows.length && start ? {
    ...start, endRow: start.startRow + view.rows.length - 1, endColumn: start.startColumn + view.rows[0].length - 1,
  } : null;
  const conflict = useMemo(() => source && output && placementError(destination === "current" ? owner : undefined, source, output, pivot),
    [source, output?.startRow, output?.startColumn, output?.endRow, output?.endColumn, destination, owner, pivot]);
  const error = stale ? "工作簿已更新，请关闭后重新打开透视表。" :
    issue || (!start ? "请输入一个有效的起始单元格，例如 F2" : "") || (!pending && (view?.issue || conflict)) || failed;
  const busy = session.saving || saving;
  const save = async (detach = false) => {
    if (busy || stale || session.offlineSession.readState().snapshot?.artifact.revision !== snapshot.artifact.revision) return;
    const create = !pivot && destination === "new";
    const target = create ? "pivot-" + crypto.randomUUID() : sheetId;
    let name = "数据透视表", suffix = 1;
    while (model.sheets.some(s => s.name === name)) name = "数据透视表 " + (++suffix);
    const commands = create ? [createSheetCommand(target, name)] : [];
    const anchor = detach ? pivot?.output : start;
    if (!anchor) return;
    const { startRow: row, startColumn: column } = anchor;
    if (detach && pivot) commands.push(detachPivotCommand(target, pivot.id));
    else if (source && fields && !error && !pending) {
      commands.push(upsertPivotCommand(target, pivot?.id ?? crypto.randomUUID(), source, fields, row, column));
    } else return;
    setSaving(true);
    try {
      if (!await session.submit(commands, "local", { expectedSnapshot: snapshot.artifact })) {
        setFailed("保存未成功，请检查数据验证规则、权限和同步状态。");
        return;
      }
      onSaved(target, row, column, detach ? "已转换为普通区域，保留当前结果" : pivot ? "已刷新数据透视表" : "已生成数据透视表");
    } catch (e) {
      setFailed(String(e));
    } finally { setSaving(false); }
  };

  const assign = (role: Role, value: string) => {
    if (!fields) return;
    const next = value === "" ? null : Number(value);
    const defaultHeader = !pivot && destination === "new" && !fields.rowLevels?.length && !fields.columnLevels?.length &&
      next !== fields.rowField && next !== fields.columnField;
    setConfig({ ...fields, [role]: next,
      ...(role === "columnField" && next === null ? { columnLevels: [], columnLabel: null, columnSort: null, columnSubtotals: false, hiddenColumnSubtotals: [] } : {}),
      ...(role === "filterField" ? { filterValue: null, additionalFilterValues: [],
        filterHeader: next !== null && (fields.filterField == null ? defaultHeader : !!fields.filterHeader) } : {}) });
  };
  const filterValues = fields?.filterValue == null ? [] : [fields.filterValue, ...fields.additionalFilterValues ?? []];
  const quickChoices = view?.choices.slice(0, 100) ?? [];
  const offset = source?.range.startColumn ?? 0;
  const options = view?.headers.map((h, i) => <option key={i} value={i + offset}>{h}</option>);
  const dimension = (role: Role) => {
    if (!fields || !view) return null;
    const sort = role === "rowField" ? "rowSort" : role === "columnField" ? "columnSort" : null;
    return <div className="ss-pivot__axis" key={role}>
      <div className="ss-pivot__field"
      onDragOver={e => { if (e.dataTransfer.types.includes("application/x-pivot-field")) e.preventDefault(); }}
      onDrop={e => {
        e.preventDefault();
        const value = e.dataTransfer.getData("application/x-pivot-field");
        if (value && view.headers[Number(value) - offset] != null) assign(role, value);
      }}>
      <label>{roles[role]}<select aria-label={roles[role]} value={fields[role] ?? ""} onChange={e => assign(role, e.target.value)}>
        {role === "columnField" && <option value="">无列分组</option>}
        {role === "filterField" && <option value="">不筛选</option>}
        {options}
      </select></label>
      {sort && <label>{roles[role]}排序<select aria-label={roles[role]+"排序"} disabled={fields[role] == null}
        value={fields[sort] ?? ""} onChange={e => setConfig({ ...fields, [sort]: e.target.value || null })}>
        <option value="">源顺序</option><option value="ascending">升序</option><option value="descending">降序</option>
      </select></label>}
      {role === "valueField" && <label>汇总方式<select aria-label="汇总方式" value={fields.aggregation}
        onChange={e => setConfig({ ...fields, aggregation: e.target.value as PivotFields["aggregation"] })}>
        {Object.entries(modes).map(([key, label]) => <option key={key} value={key}>{label}</option>)}
      </select></label>}
      {role === "valueField" && <PivotDisplay name="值显示方式" value={fields.showAs}
        fields={fields} headers={view.headers} offset={offset} base={fields.base} baseItems={view.baseItems}
        onChange={(showAs, base) => setConfig({ ...fields, showAs, base })} />}
      {role === "filterField" && fields.filterField !== null && <label>筛选取值<select aria-label="筛选取值"
        value={filterValues.length > 1 ? "multiple" : fields.filterValue === null ? "" : ":" + fields.filterValue}
        onChange={e => setConfig({ ...fields, filterValue: e.target.value === "" ? null : e.target.value.slice(1), additionalFilterValues: [] })}>
        <option value="">全部</option>
        {filterValues.length > 1 && <option disabled value="multiple">已选 {filterValues.length} 项</option>}
        {fields.filterValue !== null && !quickChoices.includes(fields.filterValue) &&
          <option value={":" + fields.filterValue}>{view.choices.includes(fields.filterValue) ? pivotFilterCaption(fields.filterValue) : "原值已不存在"}</option>}
        {quickChoices.map(key => <option key={key} value={":" + key}>{pivotFilterCaption(key)}</option>)}
      </select></label>}
      </div>
      {role === "filterField" && fields.filterField !== null && <>
        <button type="button" aria-haspopup="dialog" className="ss-pivot__add" disabled={pending || busy}
          onClick={() => setFilterOpen("settings")}>多选筛选值</button>
        <label className="ss-pivot__subtotal">
          <input type="checkbox" aria-label="显示报表筛选行" checked={!!fields.filterHeader}
            onChange={e => setConfig({ ...fields, filterHeader: e.target.checked })} />
          显示报表筛选行（占两行）
        </label>
        <small className="ss-pivot__note">筛选只改变汇总结果，下载的工作簿仍包含你有权查看的源数据。</small>
      </>}
      {role !== "filterField" && <PivotExtraFields fields={fields} axis={role} headers={view.headers} offset={offset} baseItems={view.baseItems} onChange={setConfig} />}
    </div>;
  };
  const pickerSheet = model.sheets.find(s => s.id === (picking === "source" ? sourceId : sheetId))!;
  const bounds = useMemo(() => {
    let rows = Math.max(DEFAULT_ROWS, pickerSheet.metadata.rowCount ?? 0);
    let columns = Math.max(DEFAULT_COLUMNS, pickerSheet.metadata.columnCount ?? 0);
    for (const cell of pickerSheet.cells) {
      rows = Math.max(rows, cell.row + 5);
      columns = Math.max(columns, cell.column + 5);
    }
    return { rows: Math.min(1048576, rows), columns: Math.min(16384, columns) };
  }, [pickerSheet]);
  const pickedRange = selectionRange(picked, bounds);
  const pick = (kind: "source" | "position") => {
    const r = kind === "source" ? source?.range : start;
    setPicked(r ? { kind: "cells", anchor: { row: r.startRow, column: r.startColumn }, focus: { row: r.endRow, column: r.endColumn } } : null);
    setPicking(kind);
  };
  const choose = (row: number, column: number, extend = false) => {
    const focus = { row, column };
    setPicked(old => ({ kind: "cells", focus, anchor: picking === "source" && extend && old?.kind === "cells" ? old.anchor : focus }));
  };
  const chosen = pickedRange && rangeRef(pickedRange);
  const truncated = view && (view.rows.length > 101 || view.rows[0]?.length > 30);
  return <dialog className="ss-modal ss-pivot" ref={dialog} aria-label="数据透视表"
    onKeyDown={e => e.stopPropagation()} onCancel={e => { e.preventDefault(); if (picking) setPicking(null); else if (!saving) onClose(); }}>
    {picking ? <>
      <header className="ss-modal__header"><div>
        <h2>{picking === "source" ? "选择数据范围" : "选择起始单元格"}</h2>
        <p>{pickerSheet.name} · {chosen ?? "请在下方表格中选择"}</p>
      </div></header>
      <div className="ss-pivot__picker">
        <SpreadsheetGrid dateSystem={model.metadata.dateSystem} id={snapshot.artifact.artifactId} sheetId={pickerSheet.id} sheet={pickerSheet}
          projectWindow={session.projectWindow} revision={session.revision} renderBounds={bounds}
          selection={picked} canEdit={false} editing={null} onSelect={choose}
          onSelectRow={row => picking === "source" ? setPicked({ kind: "row", row }) : choose(row, 0)}
          onSelectColumn={column => picking === "source" ? setPicked({ kind: "column", column }) : choose(0, column)}
          onSelectAll={() => picking === "source" ? setPicked({ kind: "all" }) : choose(0, 0)}
          onActivate={choose} onEditCommit={() => {}} onEditCancel={() => {}} />
      </div>
      <footer className="ss-modal__footer">
        <button className="ss-btn" onClick={() => setPicking(null)}>返回设置</button>
        <button className="ss-btn ss-btn--primary" disabled={!chosen} onClick={() => {
          if (chosen) (picking === "source" ? setAddress : setPosition)(chosen);
          setPicking(null);
        }}>使用所选位置</button>
      </footer>
    </> : <>
    <header className="ss-modal__header">
      <div><h2>{pivot ? "编辑数据透视表" : "创建数据透视表"}</h2>
        <p>首行为标题。源数据变化后，选中结果并打开透视表即可刷新。</p></div>
      <button type="button" className="ss-modal__close" aria-label="关闭数据透视表" disabled={saving} onClick={onClose}>×</button>
    </header>
    <div className="ss-pivot__body">
      <div className="ss-pivot__range">
        <label>来源工作表<select aria-label="来源工作表" value={sourceId}
          onChange={e => { setSourceId(e.target.value); setConfig(undefined); }}>
          {model.sheets.map(s => <option key={s.id} value={s.id}>{s.name}</option>)}
        </select></label>
        <div className="ss-pivot__ref">
          <label>数据范围<input aria-label="数据范围" value={address} onChange={e => setAddress(e.target.value)} /></label>
          <button aria-label="选择数据范围" title="在表格中选择范围" onClick={() => pick("source")} />
        </div>
        <label>插入位置<select aria-label="插入位置" value={destination} disabled={Boolean(pivot)}
          onChange={e => { setDestination(e.target.value); setPosition(e.target.value === "new" ? "A1" : cellRef(range.startRow, Math.min(16383, range.endColumn + 2))); setFailed(""); }}>
          {!pivot && <option value="new">新工作表</option>}<option value="current">当前工作表</option>
        </select></label>
        <div className="ss-pivot__ref">
          <label>起始单元格<input aria-label="起始单元格" value={position} onChange={e => { setPosition(e.target.value); setFailed(""); }} /></label>
          {destination === "current" && <button aria-label="选择起始单元格" title="在表格中选择位置" onClick={() => pick("position")} />}
        </div>
      </div>
      {view && fields && <div className="ss-pivot__layout">
        <div className="ss-pivot__config">
          <div className="ss-pivot__subtitle"><strong>字段设置</strong>
            <button type="button" disabled={fields.columnField === null} onClick={() => {
              if (fields.columnField === null) return;
              setConfig({ ...fields, rowField: fields.columnField, columnField: fields.rowField,
                base: swapBase(fields.base),
                additionalValues: fields.additionalValues?.map(m => ({ ...m, base: swapBase(m.base) })),
                rowLevels: fields.columnLevels, columnLevels: fields.rowLevels,
                rowSubtotals: fields.columnSubtotals, columnSubtotals: fields.rowSubtotals,
                hiddenRowSubtotals: fields.hiddenColumnSubtotals, hiddenColumnSubtotals: fields.hiddenRowSubtotals,
                rowLabel: fields.columnLabel, columnLabel: fields.rowLabel, rowSort: fields.columnSort, columnSort: fields.rowSort });
            }}>交换行列</button>
          </div>
          {(Object.keys(roles) as Role[]).map(dimension)}
          <details><summary>自定义字段名称</summary>
            {(Object.keys(captions) as (keyof typeof captions)[]).map(key =>
              <label key={key}>{captions[key]}<input aria-label={captions[key]} maxLength={128} placeholder="沿用表头"
                disabled={key === "columnLabel" && fields.columnField === null} value={fields[key] ?? ""}
                onChange={e => setConfig({ ...fields, [key]: e.target.value.trim() ? e.target.value : null })}/></label>)}
          </details>
        </div>
        <div className="ss-pivot__preview" aria-busy={pending && !issue}>
          <div className="ss-pivot__subtitle"><strong>实时预览</strong><span>{view.fields.filterValue !== null && `筛选后 ${view.matchedRecords} / `}{view.records} 条记录 · {view.headers.length} 个字段</span></div>
          <div className="ss-pivot__chips" title="拖动到左侧字段区域">
            {view.headers.slice(0, 100).map((h, i) => <span draggable key={i}
              onDragStart={e => e.dataTransfer.setData("application/x-pivot-field", String(i + offset))}>
              <b>{columnToLetters(i + offset)}</b>{h}</span>)}
          </div>
          {!issue && !stale && view.rows.length > 0 && <PivotPreviewTable view={view} />}
          <span className="ss-pivot__note">{stale || issue ? "" : pending ? "正在计算…" : output && !view.issue ?
            "输出到 " + (destination === "new" ? "新工作表" : owner.name) + " · " + rangeRef(output) : ""}
            {truncated && "（预览省略部分行列，生成时保留全部）"}</span>
        </div>
      </div>}
    </div>
    {filterOpen && fields && view && <PivotFilterDialog choices={view.choices} selected={filterValues}
      onCancel={() => filterOpen === "direct" ? onClose() : setFilterOpen(false)} onApply={([filterValue, ...additionalFilterValues]) => {
        setConfig({ ...fields, filterValue, additionalFilterValues });
        setFilterOpen(false);
      }} />}
    {error && <div className="ss-pivot__error" role="alert">{error}</div>}
    <footer className="ss-modal__footer">
      {pivot && <button type="button" className="ss-btn" style={{ marginRight: "auto" }} disabled={busy || stale}
        onClick={() => void save(true)}>转为普通区域</button>}
      <button type="button" className="ss-btn" disabled={saving} onClick={onClose}>取消</button>
      <button type="button" className="ss-btn ss-btn--primary" disabled={busy || pending || !output || !!error}
        onClick={() => void save()}>{pivot ? "刷新并应用" : destination === "new" ? "生成到新工作表" : "生成到当前表"}</button>
    </footer>
    </>}
  </dialog>;
}

// The engine materializes a rectangular grid for export. In the preview, span
// adjacent siblings only when the full parent path also matches.
function PivotPreviewTable({ view: { fields, rows, subtotalRows, subtotalColumns } }: { view: PivotPreview }) {
  const dimensions = 1 + (fields.rowLevels?.length ?? 0);
  const formats = [fields, ...fields.additionalValues ?? []].map(({ showAs }) =>
    showAs?.startsWith("percent") ? "0.00%" : undefined);
  const measures = formats.length;
  const levels = fields.columnField == null ? 0 : 1 + (fields.columnLevels?.length ?? 0);
  const reportRows = fields.filterHeader ? 2 : 0;
  const headerCount = reportRows + levels + Number(!levels || measures > 1);
  const width = rows[0].length;
  const total = levels ? width - measures : width;
  const limit = width > 30 ? dimensions + Math.floor((30 - dimensions - measures) / measures) * measures : total;
  const headers = rows.slice(reportRows, headerCount);
  const subtotalSet = new Set(subtotalColumns);
  const cellStyle = (x: number) => x >= total ? "is-total" : subtotalSet.has(x) ? "is-subtotal" : "";
  const groupHeaders = (y: number) => {
    const cells = [];
    for (let x = dimensions; x < limit;) {
      let end = x + measures;
      while (end < limit && headers.slice(0, y + 1).every(line => line[x] === line[end]) &&
          (subtotalSet.has(x) === subtotalSet.has(end) || y + 1 < levels && headers[y][x] !== "小计")) end += measures;
      cells.push(<th key={x} scope="colgroup" className={subtotalSet.has(x) && headers[y][x] === "小计" ? "is-subtotal" : ""} colSpan={end - x}>{headers[y][x]}</th>);
      x = end;
    }
    if (y === 0) cells.push(<th key="total" className="is-total" scope="colgroup" colSpan={measures} rowSpan={levels}>{headers[y][total]}</th>);
    return cells;
  };
  return <div className="ss-pivot__table-wrap">
    <table className="ss-pivot__table" aria-label="透视表预览">
      <thead>
        {reportRows > 0 && <tr className="ss-pivot__report">
          <th scope="row">{rows[0][0]}</th><th colSpan={limit + width - total - 1}>{rows[0][1]}</th>
        </tr>}
        {headers.map((line, y) => <tr key={y}>
        {y < headers.length - 1 ? <th colSpan={dimensions}>{line[dimensions - 1]}</th> :
          line.slice(0, dimensions).map((v, x) => <th key={x} scope="col">{v}</th>)}
        {y < levels ? groupHeaders(y) : line.map((v, x) => x < dimensions || (x >= limit && x < total) ? null :
          <th key={x} scope="col" className={cellStyle(x)}>{v}</th>)}
      </tr>)}</thead>
      <tbody>{rows.map((line, y) => y < headerCount || (y >= 100 && y < rows.length - 1) ? null :
        <tr key={y} className={subtotalRows.includes(y) ? "is-subtotal" : ""}>{line.map((v, x) => x >= limit && x < total ? null :
          <td key={x} className={(typeof v === "number" ? "is-num " : "") + cellStyle(x)}>
            {formatDisplayValue(v, x < dimensions ? undefined : formats[(x - dimensions) % measures])}
          </td>)}</tr>)}</tbody>
    </table>
  </div>;
}
