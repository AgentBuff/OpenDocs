import type { SmartTable } from "@open-office/schema/artifact";

export interface InsightProps<T> {
  table: SmartTable;
  busy: boolean;
  warning?: string | null;
  layer: React.ReactNode;
  revision: number;
  save: (values: T[], expected: number, done?: () => void) => void;
}
export interface Editing<T> {
  item: T;
  index: number;
  revision: number;
  remove?: boolean;
}
export function InsightEditor<T>({
  config,
  editing,
  items,
  entity,
  children,
  close,
}: {
  config: InsightProps<T>;
  editing: Editing<T>;
  items: T[];
  entity: string;
  children: React.ReactNode;
  close: () => void;
}) {
  const { index, remove, item, revision } = editing;
  const stale = revision !== config.revision;
  const title = (remove ? "删除" : index === items.length ? "添加" : "编辑") + entity;
  return (
    <dialog
      className="st-edit"
      aria-label={entity + "设置"}
      ref={(el) => {
        if (el && !el.open) el.showModal();
      }}
      onCancel={(e) => {
        e.preventDefault();
        e.stopPropagation();
        if (!config.busy) close();
      }}
    >
      {config.layer}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          if (stale || config.busy) return;
          const updated = items.slice();
          updated.splice(index, 1, ...(remove ? [] : [item]));
          config.save(updated, revision, close);
        }}
      >
        <h2>{title}</h2>
        {stale ? (
          <p role="alert">工作表已更新，请重新打开设置。</p>
        ) : (
          <fieldset disabled={config.busy}>{children}</fieldset>
        )}
        {config.warning && !stale && <p role="alert">{config.warning}</p>}
        <div className="st-actions">
          <button type="button" disabled={config.busy} onClick={close}>
            取消
          </button>
          <button className={remove ? "st-danger" : "st-primary"} disabled={config.busy || stale}>
            {(remove ? "确认删除" : "保存") + entity}
          </button>
        </div>
      </form>
    </dialog>
  );
}
