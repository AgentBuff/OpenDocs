import { useEffect, useRef, useState, type CSSProperties } from "react";
import type { FileSecurity } from "@open-office/schema/api";
import { api, ApiRequestError } from "../api.js";
import "./file-security.css";

const inks = { gray: "#737783", blue: "#2865b0", red: "#bf3439" };

export function watermarkStyle(policy: FileSecurity): CSSProperties {
  return { "--mark-angle": policy.angle + "deg", "--mark-size": policy.fontSize + "px",
    "--mark-ink": inks[policy.color], "--mark-opacity": policy.opacity / 100 } as CSSProperties;
}

export function FileSecurityDialog({ id, close }: {
  id: string; close(saved: boolean): void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [draft, setDraft] = useState<FileSecurity>();
  const [saving, setSaving] = useState(false);
  const [problem, setProblem] = useState("");
  const [reload, setReload] = useState(0);
  const [conflict, setConflict] = useState(false);
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    return () => dialog.close();
  }, []);
  useEffect(() => {
    let active = true;
    setProblem(""); setDraft(undefined); setConflict(false);
    void api.fileSecurity(id).then(value => { if (active) setDraft(value); })
      .catch(() => { if (active) setProblem("暂时无法读取安全设置。"); });
    return () => { active = false; };
  }, [id, reload]);

  const save = async () => {
    if (!draft || saving || conflict) return;
    setSaving(true); setProblem("");
    try {
      await api.fileSecurity(id, { ...draft, caption: draft.caption.trim() });
      close(true);
    } catch (error) {
      setSaving(false);
      const stale = error instanceof ApiRequestError && error.status === 409;
      setConflict(stale);
      setProblem(stale ? "设置已在其他窗口更新。请重新读取后再修改。" :
        error instanceof TypeError ? "网络中断，请重新打开核对保存结果。" : "保存失败，请检查权限和水印内容。");
    }
  };
  return <dialog ref={ref} aria-label="安全设置" className="file-security"
    onKeyDown={event => event.stopPropagation()}
    onCancel={event => { event.preventDefault(); if (!saving) close(false); }}>
    <h2>安全设置</h2>
    {document.documentElement.dataset.enforcedWatermark && <p role="status">组织已启用强制账号水印，所有成员只能下载水印 PDF。关闭文件水印不会取消此限制。</p>}
    {!draft && !problem && <p role="status">正在读取安全设置…</p>}
    {draft && <fieldset disabled={saving || conflict}>
      <legend>仅查看成员</legend>
      <label><input type="checkbox" checked={!draft.allowCopy}
        onChange={e => setDraft({ ...draft, allowCopy: !e.target.checked })} />禁止复制和下载</label>
      <p>限制复制、拖出、打印和导出。无法阻止截屏。</p>
      <label><input type="checkbox" checked={!draft.allowComments}
        onChange={e => setDraft({ ...draft, allowComments: !e.target.checked })} />禁止发表评论和回复</label>
      <hr />
      <label><input type="checkbox" checked={draft.watermark}
        onChange={e => setDraft({ ...draft, watermark: e.target.checked })} />开启文件水印</label>
      <p>所有协作者都将看到自己的账号。关闭后仍遵循共享空间的水印设置。</p>
      {draft.watermark && <>
        <div aria-label="水印预览" className="file-security__sample" style={watermarkStyle(draft)}>
          <span>{draft.caption.trim()} {draft.caption.trim() && "· "}访问者账号</span>
        </div>
        <label className="file-security__text">自定义文字
          <input aria-label="自定义文字" type="text" value={draft.caption} placeholder="例如，内部评审"
            onChange={e => setDraft({ ...draft, caption: Array.from(e.target.value).slice(0, 32).join("") })} />
        </label>
        <div className="file-security__settings">
          <label>颜色<select aria-label="水印颜色" value={draft.color}
            onChange={e => setDraft({ ...draft, color: e.target.value as FileSecurity["color"] })}>
            <option value="gray">灰色</option><option value="blue">蓝色</option><option value="red">红色</option>
          </select></label>
          <label>角度<select aria-label="水印角度" value={draft.angle}
            onChange={e => setDraft({ ...draft, angle: Number(e.target.value) as FileSecurity["angle"] })}>
            <option value="-45">−45°</option><option value="-24">−24°</option><option value="0">水平</option>
          </select></label>
          <label>字号 {draft.fontSize} px<input type="range" min="12" max="26" aria-label="水印字号"
            value={draft.fontSize} onChange={e => setDraft({ ...draft, fontSize: e.target.valueAsNumber })} /></label>
          <label>不透明度 {draft.opacity}%<input type="range" min="8" max="35" aria-label="水印不透明度"
            value={draft.opacity} onChange={e => setDraft({ ...draft, opacity: e.target.valueAsNumber })} /></label>
        </div>
      </>}
    </fieldset>}
    {problem && <p role="alert">{problem}</p>}
    <footer>
      <button type="button" disabled={saving} onClick={() => close(false)}>取消</button>
      {(conflict || (!draft && problem))
        ? <button type="button" onClick={() => setReload(n => n + 1)}>重新读取</button>
        : <button type="button" disabled={!draft || saving} onClick={() => void save()}>保存安全设置</button>}
    </footer>
  </dialog>;
}
