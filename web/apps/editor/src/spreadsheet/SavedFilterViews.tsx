import { useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import { describeFilterSpec } from "./spreadsheetFilterView.js";
import type { PersonalSpec as FilterSpec } from "../api.js";
import { api, ApiRequestError, type FilterViewChange, type SavedFilterView } from "../api.js";
import "./saved-filter-views.css";

export type SavedFilterViewsProps = {
  id: string;
  sheetId: string;
  revision: number;
  spec?: FilterSpec | null;
  apply(spec: FilterSpec, fromSaved: boolean): void;
  disabled?: boolean;
  /** Controlled modal open state. When omitted, renders an inline trigger button. */
  open?: boolean;
  onClose?: () => void;
};

export type SavedFilterViewsDialogProps = {
  id: string;
  sheetId: string;
  revision: number;
  spec?: FilterSpec | null;
  apply(spec: FilterSpec, fromSaved: boolean): void;
  close(): void;
};

type Edit = { kind: "create" } | { kind: "rename" | "replace" | "remove"; view: SavedFilterView };
const verbs = { create: "保存", rename: "重命名", replace: "更新", remove: "删除" };

export function describeSavedFilterView(spec: FilterSpec): string {
  return describeFilterSpec(spec, { includeRange: true });
}

export function SavedFilterViews(props: SavedFilterViewsProps) {
  const { open, onClose, id, sheetId, disabled } = props;
  const controlled = open !== undefined;
  const [host, show] = useState<Element | null>(null);
  const closeRef = useRef(onClose);
  closeRef.current = onClose;

  useLayoutEffect(() => {
    if (!controlled) show(null);
  }, [controlled, id, sheetId, disabled]);

  const prevContext = useRef({ id, sheetId });
  useEffect(() => {
    if (!controlled) return;
    const contextChanged = prevContext.current.id !== id || prevContext.current.sheetId !== sheetId;
    prevContext.current = { id, sheetId };
    if (open && (contextChanged || disabled)) {
      closeRef.current?.();
    }
  }, [controlled, open, id, sheetId, disabled]);

  if (controlled) {
    if (!open || disabled || typeof document === "undefined") return null;
    const target = document.querySelector("main.ss") ?? document.body;
    return createPortal(
      <SavedFilterViewsDialog
        id={props.id}
        sheetId={props.sheetId}
        revision={props.revision}
        spec={props.spec}
        apply={props.apply}
        close={() => closeRef.current?.()}
      />,
      target,
    );
  }

  return (
    <>
      <button
        type="button"
        className="ss__back"
        disabled={disabled}
        aria-haspopup="dialog"
        onClick={e => show(e.currentTarget.closest("main.ss") ?? document.body)}
      >
        我的筛选视图
      </button>
      {host && !disabled &&
        createPortal(
          <SavedFilterViewsDialog
            id={props.id}
            sheetId={props.sheetId}
            revision={props.revision}
            spec={props.spec}
            apply={props.apply}
            close={() => show(null)}
          />,
          host,
        )}
    </>
  );
}

export function SavedFilterViewsDialog({ id, sheetId, revision, spec, apply, close }: SavedFilterViewsDialogProps) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [views, setViews] = useState<SavedFilterView[]>([]);
  const [edit, setEdit] = useState<Edit>();
  const [name, setName] = useState("");
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState("");
  const [message, notify] = useState("");
  const [loaded, setLoaded] = useState<number>();
  const [refresh, reload] = useState(0);
  const live = useRef(true);
  const canSave = !!(spec?.columns.length || spec?.sort) && spec.range.startRow < spec.range.endRow;
  const changed = loaded !== undefined && revision !== loaded;
  const ready = loaded !== undefined && !busy && !changed;
  const specSignature = spec ? JSON.stringify(spec) : null;

  useLayoutEffect(() => {
    live.current = true;
    const node = dialog.current!;
    node.showModal?.();
    return () => {
      live.current = false;
      node.close?.();
    };
  }, []);

  const failed = (reason: unknown) => {
    setLoaded(undefined);
    setViews([]);
    setEdit(undefined);
    setError(
      reason instanceof ApiRequestError && reason.status === 409
        ? "视图或工作表已在其他窗口更改，请刷新列表再试。"
        : reason instanceof ApiRequestError && reason.status === 403
          ? "当前权限不允许读取或保存筛选视图。"
          : reason instanceof ApiRequestError
            ? reason.message
            : "无法同步筛选视图，请检查网络后刷新列表。",
    );
  };

  useEffect(() => {
    const controller = new AbortController();
    setBusy(true);
    setEdit(undefined);
    setError("");
    notify("");
    void api
      .filterViews(id, sheetId, undefined, controller.signal)
      .then(page => {
        if (!controller.signal.aborted) {
          setViews(page.views);
          setLoaded(page.revision);
        }
      })
      .catch(reason => {
        if (!controller.signal.aborted) failed(reason);
      })
      .finally(() => {
        if (!controller.signal.aborted) setBusy(false);
      });
    return () => controller.abort();
  }, [id, sheetId, refresh]);

  async function openView(view: SavedFilterView) {
    if (!ready) return;
    setBusy(true);
    notify("");
    try {
      // Re-read before applying. A second device may have replaced or deleted the
      // definition, without advancing the workbook revision.
      const page = await api.filterViews(id, sheetId);
      if (!live.current) return;
      const current = page.views.find(v => v.version === view.version);
      if (!current?.spec || page.revision !== revision) {
        setLoaded(page.revision);
        setViews(page.views);
        setError("视图或工作表已在其他窗口更改，请核对最新列表。");
        return;
      }
      apply(current.spec, true);
      close();
    } catch (reason) {
      if (live.current) failed(reason);
    } finally {
      if (live.current) setBusy(false);
    }
  }

  function begin(next: Edit) {
    setName(next.kind === "rename" ? next.view.name : "");
    notify("");
    setError("");
    setEdit(next);
  }

  async function submit() {
    if (!edit || !ready) return;
    const text = name.trim();
    if (edit.kind === "create" || edit.kind === "rename") {
      if (!text) return setError("请输入视图名称。");
      if (views.some(v => v.name === text)) return setError("该名称已使用，请换个名称。");
    }
    if ((edit.kind === "create" || edit.kind === "replace") && !canSave) return;
    const action: FilterViewChange =
      edit.kind === "create"
        ? { type: "create", name: text, spec: spec! }
        : edit.kind === "rename"
          ? { type: "rename", name: edit.view.name, version: edit.view.version, to: text }
          : edit.kind === "replace"
            ? { type: "replace", name: edit.view.name, version: edit.view.version, spec: spec! }
            : { type: "remove", name: edit.view.name, version: edit.view.version };
    setBusy(true);
    setError("");
    try {
      const page = await api.filterViews(id, sheetId, { expectedRevision: revision, action });
      if (!live.current) return;
      setViews(page.views);
      setLoaded(page.revision);
      setEdit(undefined);
      notify("已" + verbs[edit.kind] + "“" + (text || action.name) + "”");
    } catch (reason) {
      if (live.current) failed(reason);
    } finally {
      if (live.current) setBusy(false);
    }
  }

  const currentSummary = canSave ? describeSavedFilterView(spec!) : "";

  return (
    <dialog
      aria-label="我的筛选视图"
      ref={dialog}
      className="ss-saved-filters"
      onKeyDown={e => e.stopPropagation()}
      onPointerDown={e => e.stopPropagation()}
      onCancel={e => {
        e.preventDefault();
        if (edit && !busy) {
          setEdit(undefined);
          setError("");
        } else {
          close();
        }
      }}
    >
      <header>
        <strong>我的筛选视图</strong>
        <button type="button" aria-label="关闭筛选视图" onClick={close}>
          ×
        </button>
      </header>
      <p>仅自己可见，可在其他设备打开。保存范围、筛选和排序条件，每次打开按最新数据重新计算。</p>
      <section>
        <div>
          <strong>{canSave ? "当前筛选" : "尚未设置筛选条件"}</strong>
          <small title={currentSummary || undefined}>
            {canSave ? currentSummary : "请先在表头筛选或排序"}
          </small>
        </div>
        <button
          type="button"
          className="primary"
          disabled={!ready || !canSave || !!edit || views.length >= 20}
          onClick={() => begin({ kind: "create" })}
        >
          保存为新视图
        </button>
      </section>
      <div className="ss-saved-filters__tools">
        <strong>已保存（{views.length}/20）</strong>
        <button type="button" disabled={busy} onClick={() => reload(n => n + 1)}>
          刷新列表
        </button>
      </div>
      {changed && <p role="alert">工作表已变更，请等待同步并刷新列表。</p>}
      {error && <p role="alert">{error}</p>}
      {busy && <p role="status">正在同步…</p>}
      {message && <p role="status">{message}</p>}
      {edit && (
        <form
          onSubmit={e => {
            e.preventDefault();
            void submit();
          }}
        >
          {edit.kind === "create" || edit.kind === "rename" ? (
            <input
              aria-label="视图名称"
              autoFocus
              maxLength={60}
              placeholder="输入视图名称"
              value={name}
              onChange={e => {
                setName(e.target.value);
                setError("");
              }}
            />
          ) : (
            <span>
              {edit.kind === "remove"
                ? "删除“" + edit.view.name + "”？"
                : "用当前条件更新“" + edit.view.name + "”？"}
            </span>
          )}
          <button
            type="button"
            disabled={busy}
            onClick={() => {
              setEdit(undefined);
              setError("");
            }}
          >
            取消
          </button>
          <button className="primary" type="submit" disabled={!ready}>
            确认{verbs[edit.kind]}
          </button>
        </form>
      )}
      {!views.length && ready && <p>这张工作表还没有保存的视图。</p>}
      <ul>
        {views.map(v => {
          const isCurrent = !!v.spec && specSignature !== null && JSON.stringify(v.spec) === specSignature;
          const summary = v.spec ? describeSavedFilterView(v.spec) : "";
          return (
            <li key={v.version} aria-label={v.name} className={isCurrent ? "is-active" : undefined}>
              <div>
                <strong>
                  {v.name}
                  {isCurrent && <span className="ss-saved-filters__tag">当前条件</span>}
                </strong>
                <small title={summary || undefined}>
                  {v.spec ? summary : "原区域已变更，请更新筛选条件"}
                </small>
              </div>
              <fieldset disabled={!ready || !!edit}>
                <button type="button" disabled={!v.spec} onClick={() => void openView(v)}>
                  打开
                </button>
                <button type="button" onClick={() => begin({ kind: "rename", view: v })}>
                  重命名
                </button>
                <button type="button" disabled={!canSave} onClick={() => begin({ kind: "replace", view: v })}>
                  更新
                </button>
                <button type="button" onClick={() => begin({ kind: "remove", view: v })}>
                  删除
                </button>
              </fieldset>
            </li>
          );
        })}
      </ul>
    </dialog>
  );
}
