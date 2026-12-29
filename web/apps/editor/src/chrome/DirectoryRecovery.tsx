import { useLayoutEffect, useRef, useSyncExternalStore } from "react";
import { createPortal } from "react-dom";
import {
  directoryExpired,
  subscribeDirectory,
} from "../runtime/directoryAccess.js";
import { retryDirectoryCheck } from "../runtime/fileAccessUpdates.js";

export function DirectoryRecovery() {
  const locked = useSyncExternalStore(subscribeDirectory, directoryExpired);
  return locked ? createPortal(<RecoveryDialog />, document.body) : null;
}

function RecoveryDialog() {
  const ref = useRef<HTMLDialogElement>(null);
  const params = new URLSearchParams(location.search);
  const file = Boolean(params.get("doc") && !params.has("fill"));
  useLayoutEffect(() => {
    const dialog = ref.current!;
    document.getSelection()?.removeAllRanges();
    document.documentElement.dataset.directoryExpired = "true";
    dialog.showModal();
    return () => {
      dialog.close();
      delete document.documentElement.dataset.directoryExpired;
    };
  }, []);
  return (
    <dialog
      className="office-directory-lock"
      ref={ref}
      aria-labelledby="directory-title"
      onKeyDown={(e) => e.stopPropagation()}
      onCancel={(e) => e.preventDefault()}
    >
      <h2 id="directory-title">组织目录已过期</h2>
      <p>
        暂时无法确认你的访问权限，已隐藏页面内容。请等待管理员恢复目录同步后重新核对。
      </p>
      {file && <p>未保存的更改可能丢失，请先保留此页面。</p>}
      <button
        type="button"
        onClick={() => (file ? retryDirectoryCheck() : location.reload())}
      >
        重新核对
      </button>
      {file && <a href="/">返回工作区</a>}
    </dialog>
  );
}
