import { useEffect, useRef, useState } from "react";
import type { PresentationV5Slide } from "@open-office/schema";
import { presentationSlideOrder } from "./presentationGeometry.js";
import { buildSlideFooterCommands, footerLabel, type FooterAlignment } from "./presentationTemplates.js";
import type { PresentationSubmit } from "./usePresentationSession.js";

interface Props {
  slides: readonly PresentationV5Slide[];
  activeId: string;
  revision: number;
  title: string;
  pageSpec: { width: number; height: number };
  locked(id: string): boolean;
  busy: boolean;
  submit: PresentationSubmit;
  close(): void;
  notify(message: string): void;
}

export function PresentationFooterDialog({ slides, activeId, revision, title, pageSpec, locked, busy, submit, close, notify }: Props) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [opened] = useState({ activeId, revision });
  const [caption, setCaption] = useState(title);
  const [align, setAlign] = useState<FooterAlignment>("right");
  const [skipFirst, setSkipFirst] = useState(false);
  const [sending, setSending] = useState(false);
  const [error, setError] = useState("");
  const stale = revision !== opened.revision || activeId !== opened.activeId;
  const pages = presentationSlideOrder(slides).map((slide, i) => ({
    id: slide.id, number: i + 1, count: slide.nodes.length,
    numbered: slide.nodes.some(n => n.kind.type === "text" && n.kind.data.slideNumber),
  }));
  const current = pages.find(p => p.id === activeId);
  const targets = pages.filter(p => !p.numbered && !(skipFirst && p.number === 1));
  const blocked = targets.some(p => locked(p.id));
  const disabled = sending || busy || stale;
  useEffect(() => {
    const element = dialog.current!;
    element.showModal();
    return () => element.close();
  }, []);

  async function apply(all: boolean) {
    if (disabled) return;
    const chosen = all ? targets : current && !current.numbered ? [current] : [];
    if (!chosen.length || chosen.some(p => locked(p.id))) return;
    const commands = chosen.flatMap(p => buildSlideFooterCommands(p.id, pageSpec, caption, p.count, p.number, align));
    setSending(true);
    try {
      if (await submit(commands)) {
        notify("已为 " + chosen.length + " 张幻灯片添加自动页码");
        close();
      } else setError("无法添加页码，请检查编辑权限或页面锁。");
    } finally { setSending(false); }
  }

  return <dialog ref={dialog} aria-label="页脚页码" className="ppt-modal ppt-footer-settings"
    onCancel={e => { e.preventDefault(); if (!sending) close(); }}
    onKeyDown={event => event.stopPropagation()}>
    <header className="ppt-modal__header">
      <div><h2>页脚页码</h2><p>移动、复制或删除幻灯片后，页码自动更新。</p></div>
      <button type="button" className="ppt-modal__close" aria-label="关闭页脚页码" disabled={sending} onClick={close}>×</button>
    </header>
    <div className="ppt-modal__body">
      <div className="ppt-footer-settings__row">
        <label>页脚文字<input aria-label="页脚文字" value={caption} onChange={e => setCaption(e.target.value)} placeholder="留空只显示页码" /></label>
        <label>页码位置<select aria-label="页码位置" value={align} onChange={e => setAlign(e.target.value as FooterAlignment)}>
          <option value="left">左下角</option><option value="center">底部居中</option><option value="right">右下角</option>
        </select></label>
      </div>
      <div className="ppt-footer-settings__preview" style={{ textAlign: align }} aria-label="页脚预览">
        {footerLabel(caption, current?.number ?? 1).text}
      </div>
      <label className="ppt-footer-settings__skip"><input type="checkbox" checked={skipFirst}
        onChange={e => setSkipFirst(e.target.checked)} />批量添加时跳过首页</label>
      <p>已有自动页码的页面保持原样。批量添加将修改 {targets.length} 页。</p>
      {current?.numbered && <p>本页已有自动页码。双击页脚可编辑文字，改写数字后将转为普通文字。</p>}
      {blocked && <p role="alert">有目标页正由其他人编辑，暂时不能批量添加。</p>}
      {stale ? <p role="alert">文稿已更新，请关闭后重新打开页脚页码。</p> : error && <p role="alert">{error}</p>}
    </div>
    <footer className="ppt-modal__footer">
      <button type="button" className="ppt-btn" disabled={sending} onClick={close}>取消</button>
      <button type="button" className="ppt-btn" disabled={disabled || !targets.length || blocked} onClick={() => void apply(true)}>应用到全部</button>
      <button type="button" className="ppt-btn ppt-btn--primary" disabled={disabled || !current || current.numbered || locked(activeId)}
        onClick={() => void apply(false)}>应用到当前页</button>
    </footer>
  </dialog>;
}
