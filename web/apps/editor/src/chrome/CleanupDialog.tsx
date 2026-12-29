import { useState, useId, useLayoutEffect, useRef } from "react";

type Props = {
  stale: boolean;
  title: string;
  quantity: string;
  scoped: boolean;
  action?: "删除" | "移除";
  onCancel: () => void;
  canKeepTail?: boolean;
  onConfirm: (keepTail: boolean) => void;
};

export function CleanupDialog({ stale, title, quantity, scoped, action = "删除", canKeepTail, onCancel, onConfirm }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [keepTail, setKeepTail] = useState(!!canKeepTail);
  const description = useId();
  useLayoutEffect(() => {
    const node = dialog.current!;
    node.showModal();
    return () => node.close();
  }, []);
  return (
    <dialog
      ref={dialog}
      className="oo-info-dialog oo-cleanup-dialog"
      aria-label={title}
      aria-describedby={description}
      onCancel={onCancel}
      onKeyDown={(event) => event.stopPropagation()}
    >
      <header className="oo-info-dialog__head">
        <h2>{title}</h2>
      </header>
      <p id={description} aria-live="polite">
        {stale ? "文档或权限已变化，请取消后重新检查。" : (scoped ? "在选区中检测到 " : "在全文中检测到 ") + quantity + "，是否全部" + action + "？"}
      </p>
      {canKeepTail && <label>
        <input type="checkbox" disabled={stale} checked={keepTail} onChange={event => setKeepTail(event.target.checked)} />
        保留一张手动插入的空白尾页
      </label>}
      <footer>
        <button type="button" className="btn btn--ghost btn--sm" onClick={onCancel}>
          取消
        </button>
        <button type="button" className="btn btn--primary btn--sm" disabled={stale} onClick={() => onConfirm(keepTail)}>
          确定
        </button>
      </footer>
    </dialog>
  );
}
