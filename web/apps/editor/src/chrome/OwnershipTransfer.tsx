import { useEffect, useRef, useState } from "react";
import type { OwnershipPreview } from "@open-office/schema/api";
import { api, ApiRequestError } from "../api.js";

export function OwnershipTransfer({ id, userId, revision, sharedUrl, onCancel }: {
  id: string;
  userId: string;
  revision: number | null;
  sharedUrl: string;
  onCancel: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [plan, setPlan] = useState<OwnershipPreview>();
  const [checked, setChecked] = useState(false);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState("");
  const [rejected, setRejected] = useState(false);
  const [transactionId] = useState(() => crypto.randomUUID?.() ?? Array.from(crypto.getRandomValues(new Uint32Array(4))).join("-"));

  useEffect(() => {
    const node = dialog.current!;
    node.showModal();
    let active = true;
    void api.ownershipPreview(id, userId).then(value => {
      if (active) setPlan(value);
    }).catch(reason => {
      if (active) setError(reason instanceof ApiRequestError ? reason.message : "暂时无法核对权限，请稍后再试。");
    });
    return () => { active = false; node.close(); };
  }, [id, userId]);

  const changed = !!plan && plan.revision !== revision;
  const requesting = !!plan?.external && !plan.external.approved;
  const ready = !!plan && !plan.external?.pending && checked && !changed && !saving && !rejected;
  const submit = async () => {
    if (!plan || !ready) return;
    setSaving(true);
    setError("");
    try {
      if (requesting) {
        await api.requestTransfer(plan);
        setPlan(await api.ownershipPreview(id, userId));
        setChecked(false);
        setSaving(false);
        return;
      }
      await api.transferOwnership(plan, transactionId);
      // Enter through the shared route so the former owner cannot reuse owner
      // controls, private metadata or an unmasked sheet from the old session.
      if (dialog.current?.open) window.location.replace(sharedUrl);
    } catch (reason) {
      setSaving(false);
      if (reason instanceof ApiRequestError && reason.status < 500) {
        setRejected(true);
        setError(reason.status === 409 ? "文件、成员或共享空间已变化，请取消后重新核对。" : reason.message);
      } else {
        setError("尚未确认转交结果。可再次点击确认，系统会核对同一笔请求。");
      }
    }
  };
  return <dialog className="ownership-transfer" ref={dialog} aria-label="转交所有权"
    onKeyDown={event => event.stopPropagation()}
    onCancel={event => { event.preventDefault(); if (!saving) onCancel(); }}>
    <h2>转交所有权</h2>
    {!plan && !error && <p role="status">正在核对文件和接收人…</p>}
    {plan && <>
      <div className="ownership-transfer__target">
        <div>{plan.title}</div>
        <small>新所有者</small> <strong>{plan.userId}</strong>
      </div>
      {plan.external && <p className="ownership-transfer__warning">
        从组织「{plan.external.from}」转交至「{plan.external.to}」会移除原组织和部门授权，保留直接授权。
        {plan.external.approved ? "审批已通过，请再次核对后完成转交。" : plan.external.pending
          ? "正在等待本组织审批人处理。通过后请重新打开转交窗口确认。" :
          "申请有效期 24 小时。请本组织已获直接编辑权限的审批人在分享面板处理。新申请将替换本文件原有申请。"}
      </p>}
      <p>对方将能管理权限、访问历史版本和删除文件。你将成为可编辑成员，无法自行撤回转交。</p>
      <p>文件将移到对方的个人根目录，原收藏标记清除。链接、内容和版本保留。</p>
      {plan.documentProtected && <p>文档保护和密码保留，请另行告知接收人。</p>}
      {plan.spreadsheetProtected && <p>新所有者将看到完整工作簿。转交后，你也要遵守表格保护规则。</p>}
      {plan.spaces.map(space => <p key={space.id} className={space.retained ? "" : "ownership-transfer__warning"}>
        {space.retained ? "保留在共享空间" : "对方未加入，将移出共享空间"}「{space.name}」
      </p>)}
      {changed && <p role="alert">文件有未同步的更改或版本变化，请取消后重新核对。</p>}
      <label><input type="checkbox" checked={checked} disabled={saving || changed || rejected}
        onChange={event => setChecked(event.target.checked)} />我已核对接收人和权限变化</label>
    </>}
    {error && <p role="alert">{error}</p>}
    <footer>
      <button type="button" disabled={saving} onClick={onCancel}>取消转交</button>
      <button type="button" className="ownership-transfer__confirm" disabled={!ready} onClick={() => void submit()}>
        {saving ? "正在提交…" : plan?.external?.pending ? "等待审批" : requesting ? "申请跨组织转交" : "确认转交"}
      </button>
    </footer>
  </dialog>;
}

export function TransferApproval({ id }: { id: string }) {
  const [plan, setPlan] = useState<Awaited<ReturnType<typeof api.reviewTransfer>>>(null);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState("");
  useEffect(() => {
    let live = true;
    api.reviewTransfer(id).then(next => { if (live) setPlan(next); })
      .catch(() => { if (live) setMessage("未能核对转交申请，请重新打开分享。"); });
    return () => { live = false; };
  }, [id]);
  const decide = async (approve: boolean) => {
    if (!plan || busy) return;
    setBusy(true);
    try {
      await api.decideTransfer(id, plan.requestId, approve);
      setMessage(approve ? "已批准，原所有者仍需确认转交。" : "已拒绝本次转交申请。");
    } catch {
      setMessage("申请、文件或权限已变化，请重新打开分享核对。");
    } finally { setPlan(null); setBusy(false); }
  };
  if (!plan) return message ? <p role="status">{message}</p> : null;
  return <section aria-label="跨组织转交审批">
    <strong>跨组织转交审批</strong>
    <p>{plan.ownerId} 申请将版本 {plan.revision} 转交给组织「{plan.to}」的 {plan.userId}。
      接收人将能访问所有历史版本并管理权限。原组织范围授权将移除，直接授权保留。</p>
    <div className="document-share__actions">
      <button disabled={busy} type="button" onClick={() => void decide(false)}>拒绝申请</button>
      <button disabled={busy} type="button" onClick={() => void decide(true)}>批准跨组织转交</button>
    </div>
  </section>;
}
