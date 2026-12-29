import { useLayoutEffect, useMemo, useRef, useState, type ReactNode, type HTMLAttributes } from "react";
import type { SemanticCommandInput } from "@open-office/sdk";
import type { SheetModel, SmartField } from "@open-office/schema/artifact";
import { recordCommands, smartPaste, type RecordRow } from "./smartTable.js";
import { RecordFields } from "./SmartFieldInput.js";

export type SmartGridEdit = {
  sheet: SheetModel;
  revision: number;
  busy: boolean;
  warning: string | null;
  layer: ReactNode;
  append?: number;
  report: (message: string) => void;
  write: (make: () => SemanticCommandInput[], expected: number, success: () => void) => Promise<void>;
};

type Draft = {
  anchor: HTMLTableCellElement;
  body: Element | null;
  revision: number;
  sheet: SheetModel;
  column: number;
  record: RecordRow;
  order: RecordRow[];
  append?: number;
  value: unknown;
  paste?: string;
};

function cellTarget(body: Element | null, order: RecordRow[], row: number, column: number, width: number) {
  const index = row * width + column;
  const target = order[Math.floor(index / width)];
  if (target && body) return { body, selector: '[data-smart-cell="' + target.row + ':' + index % width + '"]' };
}

function focusCell(target: ReturnType<typeof cellTarget>) {
  const element = target?.body.querySelector<HTMLElement>(target.selector);
  element?.focus({ preventScroll: true });
  element?.scrollIntoView({ block: "nearest", inline: "nearest" });
}

export function useSmartGrid(edit: SmartGridEdit | undefined, rows: RecordRow[], fields: SmartField[], complete: boolean) {
  const [draft, setDraft] = useState<Draft>();
  const pendingFocus = useRef<ReturnType<typeof cellTarget>>(undefined);
  // Closing the modal restores its old focus. Inserting a record also replaces
  // the append cell with a new tbody cell. Focus only after React commits both.
  useLayoutEffect(() => {
    if (draft || !pendingFocus.current) return;
    focusCell(pendingFocus.current);
    pendingFocus.current = undefined;
  }, [draft]);
  const append = complete && edit?.append != null && edit.append < 1048576
    ? { row: edit.append, values: [] } : undefined;
  const order = append ? [...rows, append] : rows;
  function cell(record: RecordRow, column: number): HTMLAttributes<HTMLTableCellElement> {
    if (!edit) return {};
    const field = fields[column];
    const start = (anchor: HTMLTableCellElement, value = record.values[column], paste?: string) => {
      if (edit.busy) return;
      edit.report("");
      setDraft({ anchor, body: anchor.closest(".st-body"), sheet: edit.sheet, revision: edit.revision, column, record, order, append: append?.row, value, paste });
    };
    const address = record.row + ":" + column;
    return {
      ...{ "data-smart-cell": address },
      tabIndex: column === 0 && order[0] === record ? 0 : -1,
      title: "编辑" + field.name + " · 回车或 F2 编辑，方向键移动，可粘贴多格",
      onClick: e => { e.stopPropagation(); start(e.currentTarget); },
      onPaste: e => {
        const text = e.clipboardData.getData("text/plain");
        if (!text) return;
        e.preventDefault();
        start(e.currentTarget, undefined, text);
      },
      onKeyDown: e => {
        if (e.nativeEvent.isComposing || e.ctrlKey || e.altKey || e.metaKey) return;
        const dr = Number(e.key === "ArrowDown") - Number(e.key === "ArrowUp");
        const dc = Number(e.key === "ArrowRight") - Number(e.key === "ArrowLeft");
        if (dr || dc) {
          e.preventDefault();
          focusCell(cellTarget(e.currentTarget.closest(".st-body"), order, order.indexOf(record) + dr, column + dc, fields.length));
        } else if (e.key === "Enter" || e.key === "F2") {
          e.preventDefault();
          start(e.currentTarget);
        } else if (e.key === "Delete" || e.key === "Backspace") {
          e.preventDefault();
          start(e.currentTarget, null);
        } else if (e.key === " " && field.kind === "checkbox") {
          e.preventDefault();
          start(e.currentTarget, !record.values[column]);
        } else if (e.key.length === 1 && (field.kind === "text" || field.kind === "number")) {
          e.preventDefault();
          start(e.currentTarget, e.key);
        }
      },
    };
  }
  const quickEditor = draft && edit && (
    <CellEditor draft={draft} edit={edit} close={target => {
      pendingFocus.current = target;
      setDraft(undefined);
    }} />
  );
  return { cell, quickEditor, append };
}

function CellEditor({ draft, edit, close }: { draft: Draft; edit: SmartGridEdit; close: (target: ReturnType<typeof cellTarget>) => void }) {
  const { sheet, revision, column, record, anchor, order, append } = draft;
  const fields = sheet.metadata.smartTable!.fields;
  const field = fields[column];
  const [value, change] = useState(draft.value);
  const [paste, setPaste] = useState(draft.paste);
  const [loading, setLoading] = useState(false);
  const dialog = useRef<HTMLDialogElement>(null);
  const index = order.indexOf(record);
  const batch = useMemo(() => {
    if (paste === undefined) return;
    try {
      const targets = order.slice(index, append == null ? order.length : -1);
      return { plan: smartPaste(sheet, targets, append, column, paste) };
    } catch (e) {
      return { error: e instanceof Error ? e.message : "粘贴内容无效" };
    }
  }, [paste, sheet, order, index, append, column]);
  const plan = batch?.plan;
  const busy = edit.busy || loading;
  const stale = edit.revision !== revision && !busy;
  const error = stale ? "内容已更新，请取消后重新核对。未覆盖其他人的改动。" : edit.warning || batch?.error;
  const disabled = busy || stale || (batch != null && !plan);
  const finish = (dr = 0, dc = 0) => {
    edit.report("");
    const next = record.row === append && dr === 1 && !batch
      ? [...order, { row: append + 1, values: [] }] : order;
    close(cellTarget(draft.body, next, index + dr, column + dc, fields.length));
  };
  function commit(dr = 0, dc = 0) {
    if (disabled) return;
    // Native date controls can finish their change event on blur. Capture the
    // validated input at submit time, before the asynchronous write starts.
    const date = dialog.current?.querySelector<HTMLInputElement>('input[type="date"]');
    const incomplete = date?.validity.badInput;
    const submitted = date ? date.value : value;
    void edit.write(() => {
      if (plan) return plan.commands;
      if (incomplete)
        throw new Error("请输入完整日期");
      const values = record.values.slice();
      values[column] = submitted;
      return recordCommands(sheet, record, values);
    }, revision, () => finish(dr, dc));
  }
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    const position = () => {
      const box = anchor.getBoundingClientRect();
      node.style.left = Math.max(8, Math.min(box.left, window.innerWidth - node.offsetWidth - 8)) + "px";
      node.style.top = Math.max(8, Math.min(box.top, window.innerHeight - node.offsetHeight - 8)) + "px";
    };
    position();
    const observer = new ResizeObserver(position);
    observer.observe(node);
    window.addEventListener("resize", position);
    return () => {
      observer.disconnect();
      window.removeEventListener("resize", position);
      node.close();
    };
  }, [anchor]);
  useLayoutEffect(() => {
    const el = dialog.current?.querySelector<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>("textarea,input,select");
    el?.focus();
    if (el instanceof HTMLInputElement && el.type === "text" && draft.value === record.values[column]) el.select();
  }, [batch != null]);
  return (
    <dialog className="st-cell-editor" ref={dialog} aria-label="智能表单元格"
      onCancel={e => { e.preventDefault(); e.stopPropagation(); if (!busy) finish(); }}
      onKeyDown={e => {
        e.stopPropagation();
        if (busy || e.nativeEvent.isComposing || e.keyCode === 229) return;
        const input = e.target as HTMLElement;
        if (input.closest("button") || input.matches('input[type="file"]')) return;
        if (e.key === "Enter" && (!batch || e.ctrlKey || e.metaKey)) {
          e.preventDefault();
          commit(e.shiftKey ? -1 : 1);
        } else if (e.key === "Tab" && !batch && !e.altKey && !e.ctrlKey && !e.metaKey) {
          e.preventDefault();
          commit(0, e.shiftKey ? -1 : 1);
        }
      }}
      onPaste={e => {
        if (batch || busy) return;
        const text = e.clipboardData.getData("text/plain");
        if (!text || (!/[\t\n\r]/.test(text) && (e.target as HTMLElement).matches('input[type="text"]'))) return;
        e.preventDefault();
        edit.report("");
        setPaste(text);
      }}>
      {edit.layer}
      <small>{record.row === append ? "新记录" : "记录 " + record.row} · {batch ? "从「" + field.name + "」开始粘贴" : "编辑单元格"}</small>
      {batch ? <>
        <textarea aria-label="粘贴内容" placeholder="从表格复制，列间用制表符分隔" value={paste} disabled={busy}
          onChange={e => { edit.report(""); setPaste(e.target.value); }} />
        {plan && <>
          <strong>{plan.matrix.length} 行 × {plan.width} 列 · 新增 {plan.created} 条 · 空白单元格将清除原值</strong>
          <div className="st-paste-preview"><table>
            <thead><tr><th>记录</th>{fields.slice(column, column + plan.width).map(f => <th key={f.name}>{f.name}</th>)}</tr></thead>
            <tbody>{plan.matrix.slice(0, 5).map((row, i) => <tr key={i}>
              <td>{plan.rowNumbers[i]}</td>
              {row.map((raw, j) => <td key={j}>{raw || "—"}</td>)}
            </tr>)}</tbody>
          </table></div>
          {plan.matrix.length > 5 && <small>预览前 5 行，保存时应用所有行。</small>}
        </>}
      </> : <>
        <RecordFields fields={[field]} values={[value]} cell readonly={busy}
          set={next => { edit.report(""); change(next[0]); }} report={edit.report} setPending={setLoading} />
        <small>Enter 保存并下移 · Tab 保存并换列 · Esc 取消</small>
      </>}
      {error && <p role="alert">{error}</p>}
      <div className="st-cell-actions">
        {!batch && <button disabled={busy} onClick={() => { edit.report(""); setPaste(""); }}>粘贴多格</button>}
        <button disabled={busy} onClick={() => finish()}>取消编辑</button>
        <button className="st-primary" disabled={disabled} onClick={() => commit()}>{batch ? "确认粘贴" : "保存单元格"}</button>
      </div>
    </dialog>
  );
}
