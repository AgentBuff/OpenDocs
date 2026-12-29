import { useEffect, useRef, useState } from "react";
import { api, type DocumentProtectionMode, type DocumentProtectionUpdate } from "../api.js";
import "./documentProtection.css";

interface Props {
  id: string;
  paragraphs: {id:string;label:string}[];
  editableCount: number;
  mode: DocumentProtectionMode | undefined;
  owner: boolean;
  offline: boolean;
  hasPrompt: boolean;
  onClose: () => void;
  onLocal: () => void;
  onApply: (mode: DocumentProtectionMode, password: string, grants?: DocumentProtectionUpdate["grants"]) => Promise<void>;
}

export function DocumentProtectionDialog({ id, paragraphs, editableCount, mode, owner, offline, hasPrompt, onClose, onLocal, onApply }: Props) {
  const ref = useRef<HTMLDialogElement>(null);
  const [choice, setChoice] = useState<Exclude<DocumentProtectionMode, "off">>("readOnly");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [members, setMembers] = useState<string[]>([]);
  const [recipient, setRecipient] = useState("");
  const [grants, setGrants] = useState<NonNullable<DocumentProtectionUpdate["grants"]>>([]);
  const starting = mode === "off";
  const canApply = owner && !offline && !!mode;
  useEffect(() => {
    if (!starting || !canApply) return;
    let current = true;
    api.documentCollaborators(id).then(list => {
      if (current) setMembers(list.filter(row => row.role === "editor").map(row => row.userId));
    }).catch(() => { if (current) setError("无法加载编辑成员，暂不能分配可编辑段落。"); });
    return () => { current = false; };
  }, [id, starting, canApply]);
  useEffect(() => {
    const el = ref.current!;
    el.showModal();
    return () => el.close();
  }, []);

  return (
    <dialog
      ref={ref}
      className="document-protection"
      aria-label="限制编辑"
      onCancel={(event) => {
        event.preventDefault();
        if (!busy) onClose();
      }}
    >
      <form
        onSubmit={async (event) => {
          event.preventDefault();
          if (busy || !canApply) return;
          const form = new FormData(event.currentTarget);
          const password = String(form.get("password") ?? "");
          if (!password.trim()) return setError("请输入保护密码");
          if (starting && password !== form.get("confirm")) return setError("两次输入的密码不一致");
          setError("");
          setBusy(true);
          try {
            await onApply(starting ? choice : "off", password, starting && choice === "readOnly" && grants.length ? grants : undefined);
            onClose();
          } catch (err) {
            setError(err instanceof Error ? err.message : "操作失败，请重试");
            setBusy(false);
          }
        }}
      >
        <h2>限制编辑</h2>
        {starting && canApply && (
          <>
            <p>保护对所有人有效，包括你自己。解除时需要密码，遗忘后无法找回。</p>
            <fieldset disabled={busy} aria-label="允许的操作">
              <label>
                <input type="radio" aria-label="整篇只读" name="mode" checked={choice === "readOnly"} onChange={() => setChoice("readOnly")} />
                <span>
                  整篇只读<small>保留阅读和评论，锁定全部正文和控件。</small>
                </span>
              </label>
              <label>
                <input type="radio" aria-label="仅批注" name="mode" checked={choice === "commentsOnly"} onChange={() => setChoice("commentsOnly")} />
                <span>仅批注<small>允许评论和回复，不能提出或处理修订。</small></span>
              </label>
              <label>
                <input type="radio" aria-label="仅修订" name="mode" checked={choice === "suggestionsOnly"} onChange={() => setChoice("suggestionsOnly")} />
                <span>仅修订<small>编辑者的修改作为建议提交，解除保护后再接受或拒绝。可继续评论。</small></span>
              </label>
              <label>
                <input
                  type="radio"
                  aria-label="仅填写格式文本控件"
                  name="mode"
                  checked={choice === "controlsOnly"}
                  disabled={!hasPrompt}
                  onChange={() => setChoice("controlsOnly")}
                />
                <span>
                  仅填写格式文本控件
                  <small>
                    {hasPrompt
                      ? "有编辑权限的人仍可填写已有的格式文本控件。"
                      : "请先从「插入」的「文档控件」添加格式文本控件。"}
                  </small>
                </span>
              </label>
            </fieldset>
            {choice === "readOnly" && !!paragraphs.length && <details className="document-protection__exceptions">
              <summary>开放指定段落{grants.length > 0 && " · 已选 " + grants.length + " 项"}</summary>
              {members.length === 0 ? <small>请先在分享中添加可编辑成员。</small> : <>
                <small>仅允许修改勾选段落的文字，成员降权或移除后授权失效。</small>
                <select aria-label="段落编辑成员" disabled={busy} value={recipient} onChange={e => setRecipient(e.target.value)}>
                  <option value="">选择编辑成员</option>
                  {members.map(member => <option key={member} value={member}>{member}</option>)}
                </select>
                {recipient && <div className="document-protection__paragraphs">
                  {paragraphs.map(({id,label},i) => {
                    const matches = (g: (typeof grants)[number]) => g.userId === recipient && g.blockId === id;
                    return <label key={id}><input type="checkbox" disabled={busy}
                      checked={grants.some(matches)} onChange={e => setGrants(e.target.checked
                        ? [...grants,{userId:recipient,blockId:id}] : grants.filter(g => !matches(g)))} />
                      {i + 1}. {label}</label>;
                  })}
                </div>}
              </>}
            </details>}
          </>
        )}
        {!starting && mode && (
          <p>{mode === "commentsOnly" ? "已启用仅批注。可以评论和回复，不能提出或处理修订。"
            : mode === "suggestionsOnly" ? "已启用仅修订。修改将作为建议提交，解除保护后可接受或拒绝。"
            : mode === "readOnly" ? (editableCount ? "你可以编辑 " + editableCount + " 个标记段落。" : "已启用整篇只读。未获单独授权的正文和控件已锁定。") : "已启用保护。仅允许填写已有的格式文本控件。"}</p>
        )}
        {!owner && <p>只有文档所有者可以设置和解除保护。</p>}
        {offline && <p role="alert">暂时无法确认保护状态，联网后自动重试。</p>}
        {canApply && (
          <>
            <label className="document-protection__field">
              保护密码
              <input
                type="password"
                name="password"
                maxLength={128}
                autoComplete={starting ? "new-password" : "current-password"}
                disabled={busy}
              />
            </label>
            {starting && (
              <label className="document-protection__field">
                确认密码
                <input type="password" name="confirm" maxLength={128} autoComplete="new-password" disabled={busy} />
              </label>
            )}
          </>
        )}
        {error && <p role="alert">{error}</p>}
        <footer>
          {starting && (
            <button type="button" className="local" disabled={busy} onClick={onLocal}>
              仅本窗口只读
            </button>
          )}
          <button type="button" disabled={busy} onClick={onClose}>
            {canApply ? "取消" : "关闭"}
          </button>
          {canApply && (
            <button type="submit" disabled={busy || (starting && choice === "controlsOnly" && !hasPrompt)}>
              {busy ? "处理中…" : starting ? "启动保护" : "解除保护"}
            </button>
          )}
        </footer>
      </form>
    </dialog>
  );
}
