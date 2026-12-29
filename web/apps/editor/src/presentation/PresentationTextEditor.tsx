import { useCallback, useEffect, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";
import { WebLinkDialog } from "./PresentationLinks.js";
import { parsePresentationV5ProjectedNode, type PresentationV5Link, type PresentationV5Node, type PresentationV5RichText, type PresentationV5TextStyle } from "@open-office/schema";
import { useArtifactInputDraft } from "../runtime/artifactInputDrafts.js";

import { patchPresentationParagraphRange, patchPresentationTextRange, preservePresentationText, presentationRangeStyle, presentationTextStyle, type PresentationTextPatch } from "./PresentationRichText.js";

type VerticalAlign = "top" | "middle" | "bottom";
type ParagraphPatch = Parameters<typeof patchPresentationParagraphRange>[3];

export interface TextFormatTarget {
  id: string;
  style: PresentationV5TextStyle;
  paragraph?: PresentationV5RichText["paragraphs"][number];
  verticalAlign: VerticalAlign;
  applyStyle: (patch: PresentationTextPatch) => void;
  applyParagraph: (patch: ParagraphPatch) => void;
  alignFrame: (value: VerticalAlign) => void;
  editLink: () => boolean;
  commit: () => void;
}

export function PresentationTextEditor({ node, body: initialBody, pointScale, onSave, onCancel, onTarget }: {
  onTarget?: (target: TextFormatTarget | null) => void;
  pointScale: number;
  node: PresentationV5Node;
  body: PresentationV5RichText;
  onSave: (node: PresentationV5Node, body: PresentationV5RichText, align?: VerticalAlign) => boolean | Promise<boolean>;
  onCancel: () => void;
}) {
  const draft = useArtifactInputDraft(`presentation:${node.id}`, initialBody, (value): value is PresentationV5RichText => {
    try {
      if (node.kind.type !== "text") return false;
      parsePresentationV5ProjectedNode({ ...node, kind: { type: "text", data: { frame: { ...node.kind.data.frame, body: value } } } }, { assetIds: [], slideNodeIds: [node.id, ...(node.parentId ? [node.parentId] : [])] });
      return true;
    } catch { return false; }
  });
  const [body, setBody] = useState(initialBody);
  const [verticalAlign, setVerticalAlign] = useState<VerticalAlign>(node.kind.type === "text" ? node.kind.data.frame.verticalAlign : "top");
  const typing = useRef<{ at: number; style: PresentationV5TextStyle } | null>(null);
  const [selectionVersion, setSelectionVersion] = useState(0);
  const bodyRef = useRef(initialBody);
  const editorRef = useRef<HTMLTextAreaElement>(null);
  const selection = useRef({ start: 0, end: [...initialBody.text].length });
  const composing = useRef(false);
  const blurred = useRef(false);
  const cancelled = useRef(false);
  const [linkRange, setLinkRange] = useState<{ start: number; end: number; source: PresentationV5RichText } | null>(null);
  const inDialog = useRef(false);
  const editLink = () => {
    if (cancelled.current || composing.current || !editorRef.current) return false;
    const source = bodyRef.current;
    let { start, end } = syncSelection();
    if (start === end) {
      const run = source.runs.find(r => r.style.link && r.start <= start && start < r.end)
        ?? source.runs.find(r => r.style.link && r.end === start);
      if (!run) return false;
      const same = (r: typeof run) => r.style.link?.url === run.style.link?.url && r.style.link?.tooltip === run.style.link?.tooltip;
      start = run.start;
      end = run.end;
      const at = source.runs.indexOf(run);
      for (let i = at - 1; i >= 0 && same(source.runs[i]!); i--) start = source.runs[i]!.start;
      for (let i = at + 1; i < source.runs.length && same(source.runs[i]!); i++) end = source.runs[i]!.end;
    }
    inDialog.current = true;
    setLinkRange({ start, end, source });
    return true;
  };
  // A modal keeps its opener inert until React unmounts it. Restore focus
  // after closing, including the browser's UTF-16 selection offsets.
  const closeLink = () => setLinkRange(null);
  useEffect(() => {
    if (linkRange || !inDialog.current) return;
    inDialog.current = false;
    const editor = editorRef.current;
    if (!editor) return;
    const { start, end } = selection.current;
    const chars = [...editor.value];
    editor.focus();
    editor.setSelectionRange(chars.slice(0, start).join("").length, chars.slice(0, end).join("").length);
  }, [linkRange]);
  const applyLink = (link?: PresentationV5Link) => {
    if (!linkRange || linkRange.source !== bodyRef.current || draft.conflicted) return "文字已变化，请重新选择文字";
    const next = patchPresentationTextRange(linkRange.source, linkRange.start, linkRange.end, { link });
    typing.current = null;
    bodyRef.current = next;
    setBody(next);
    draft.update(next);
    return null;
  };

  useEffect(() => {
    if (JSON.stringify(bodyRef.current) === JSON.stringify(draft.value)) return;
    setBody(draft.value);
    bodyRef.current = draft.value;
    selection.current = { start: 0, end: [...draft.value.text].length };
  }, [draft.value, node.id]);

  const commit = useCallback((force = false) => {
    if (cancelled.current || (draft.conflicted && !force)) return;
    const value = bodyRef.current;
    void Promise.resolve(onSave(node, value, verticalAlign)).then(accepted => { if (accepted) draft.clearIf(value); });
  }, [node, onSave, draft, verticalAlign]);

  const syncSelection = () => {
    const editor = editorRef.current;
    if (!editor) return selection.current;
    selection.current = {
      start: [...editor.value.slice(0, editor.selectionStart)].length,
      end: [...editor.value.slice(0, editor.selectionEnd)].length,
    };
    return selection.current;
  };
  const applyStyle = (patch: PresentationTextPatch) => {
    if (!editorRef.current || composing.current || cancelled.current) return;
    const { start, end } = syncSelection();
    if (start === end) {
      const style = typing.current?.at === start ? typing.current.style : presentationRangeStyle(bodyRef.current, start, end);
      typing.current = { at: start, style: { ...style, ...(typeof patch === "function" ? patch(style) : patch) } };
      setSelectionVersion(v => v + 1);
      return;
    }
    const next = patchPresentationTextRange(bodyRef.current, selection.current.start, selection.current.end, patch);
    bodyRef.current = next;
    setBody(next);
    draft.update(next);
  };

  const applyParagraph = (patch: ParagraphPatch) => {
    if (!editorRef.current || composing.current || cancelled.current) return;
    syncSelection();
    const next = patchPresentationParagraphRange(bodyRef.current, selection.current.start, selection.current.end, patch);
    bodyRef.current = next;
    setBody(next);
    draft.update(next);
  };
  const selectedStyle = typing.current?.at === selection.current.start && selection.current.start === selection.current.end
    ? typing.current.style : presentationRangeStyle(body, selection.current.start, selection.current.end);
  const selectedParagraph = body.paragraphs.find(p => p.start <= selection.current.start && selection.current.start < p.end) ?? body.paragraphs.at(-1);

  // The ribbon edits this draft until the editor commits or cancels. Keep the
  // save callback fresh without publishing a new target on every parent render.
  const commitRef = useRef(commit);
  useLayoutEffect(() => { commitRef.current = commit; });
  useLayoutEffect(() => {
    onTarget?.({
      id: node.id, style: selectedStyle, paragraph: selectedParagraph, verticalAlign,
      editLink, applyStyle, applyParagraph, alignFrame: setVerticalAlign, commit: () => commitRef.current(),
    });
  }, [body, selectionVersion, verticalAlign, node.id, onTarget]);
  useLayoutEffect(() => () => onTarget?.(null), [onTarget]);

  return <div className="presentation-studio__text-edit-surface" onPointerDown={(event) => event.stopPropagation()}>
    {linkRange && createPortal(<WebLinkDialog
      close={closeLink}
      selection={{
        text: [...linkRange.source.text].slice(linkRange.start, linkRange.end).join(""),
        link: presentationRangeStyle(linkRange.source, linkRange.start, linkRange.end).link,
        remove: !draft.conflicted && linkRange.source === body && body.runs.some(run => run.style.link && run.start < linkRange.end && run.end > linkRange.start)
          ? async () => applyLink() : undefined,
      }}
      save={async (url, _label, tooltip) => applyLink({ url, ...(tooltip ? { tooltip } : {}) })}
    />, document.body)}
    {draft.conflicted && <div role="alert">远端文字已变化，你的输入草稿仍保留。<button onPointerDown={event => event.preventDefault()} onClick={() => { draft.acceptRemoteBaseline(); commit(true); }}>保留我的输入</button><button onPointerDown={event => event.preventDefault()} onClick={() => { draft.clear(); onCancel(); }}>使用远端文字</button></div>}
    {draft.warning && <div role="alert">{draft.warning}</div>}
    <div className="presentation-studio__text-range-toolbar" role="toolbar" aria-label="所选文字格式">
      {(["bold", "italic", "underline"] as const).map((property) => <button
        key={property}
        type="button"
        aria-label={property === "bold" ? "加粗所选文字" : property === "italic" ? "倾斜所选文字" : "为所选文字添加下划线"}
        onPointerDown={(event) => event.preventDefault()}
        aria-pressed={selectedStyle[property]}
        onClick={() => {
          applyStyle({ [property]: !selectedStyle[property] });
        }}
      >{property === "bold" ? "B" : property === "italic" ? "I" : "U"}</button>)}
      <button type="button" aria-label="设置所选文字链接" title="设置文字链接 (Ctrl/⌘+K)"
        aria-pressed={Boolean(selectedStyle.link)}
        disabled={selection.current.start === selection.current.end && !body.runs.some(run => run.style.link && run.start <= selection.current.start && run.end >= selection.current.start)}
        onPointerDown={e => e.preventDefault()} onClick={editLink}>
        <svg width="15" height="15" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" aria-hidden="true">
          <path d="m7 13 6-6m-5 0 3-3a3.5 3.5 0 1 1 5 5l-3 3m-1 1-3 3a3.5 3.5 0 1 1-5-5l3-3" />
        </svg>
      </button>
      <span className="presentation-studio__text-range-divider" aria-hidden="true" />
      {(["left", "center", "right", "justify"] as const).map((alignment) => <button
        key={alignment}
        type="button"
        aria-label={`${alignment === "left" ? "左" : alignment === "center" ? "居中" : alignment === "right" ? "右" : "两端"}对齐所选段落`}
        aria-pressed={selectedParagraph?.alignment === alignment}
        onPointerDown={(event) => event.preventDefault()}
        onClick={() => applyParagraph({ alignment })}
      >{alignment === "left" ? "L" : alignment === "center" ? "C" : alignment === "right" ? "R" : "J"}</button>)}
      <button type="button" aria-label="切换所选段落项目符号" aria-pressed={selectedParagraph?.list?.type === "bullet"} onPointerDown={(event) => event.preventDefault()} onClick={() => applyParagraph({ list: selectedParagraph?.list?.type === "bullet" ? null : { type: "bullet" } })}>•</button>
      <button type="button" aria-label="切换所选段落编号" aria-pressed={selectedParagraph?.list?.type === "ordered"} onPointerDown={(event) => event.preventDefault()} onClick={() => applyParagraph({ list: selectedParagraph?.list?.type === "ordered" ? null : { type: "ordered", startAt: 1 } })}>1.</button>
    </div>
    <textarea
    ref={editorRef}
    className="presentation-studio__text-editor"
    style={{
      fontSize: 12 * pointScale,
      ...presentationTextStyle(
        selectedStyle,
        pointScale,
      ),
    }}
    autoFocus
    aria-label="编辑文本对象"
    value={body.text}
    onSelect={(event) => {
      selection.current = {
        start: [...event.currentTarget.value.slice(0, event.currentTarget.selectionStart)].length,
        end: [...event.currentTarget.value.slice(0, event.currentTarget.selectionEnd)].length,
      };
      if (typing.current && (selection.current.start !== typing.current.at || selection.current.end !== typing.current.at)) typing.current = null;
      setSelectionVersion((current) => current + 1);
    }}
    onChange={(event) => {
      let next = preservePresentationText(bodyRef.current, event.currentTarget.value);
      const { start, end } = syncSelection();
      const preset = typing.current;
      if (preset && start === end && start > preset.at && [...next.text].length - [...bodyRef.current.text].length === start - preset.at) {
        const { link: _target, ...format } = preset.style;
        next = patchPresentationTextRange(next, preset.at, start, format);
        preset.at = start;
      } else typing.current = null;
      bodyRef.current = next;
      setBody(next);
      draft.update(next);
    }}
    onCompositionStart={() => {
      composing.current = true;
    }}
    onCompositionEnd={() => {
      composing.current = false;
      if (blurred.current) commit();
    }}
    onFocus={() => { blurred.current = false; }}
    onBlur={(event) => {
      if (inDialog.current) return;
      if (event.relatedTarget instanceof Element && event.relatedTarget.closest(".pptr__type, .pptr__paragraph, .pptr__format-popup")) return;
      blurred.current = true;
      if (!composing.current) commit();
    }}
    onKeyDown={(event) => {
      if (composing.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === "k") {
        event.preventDefault();
        event.stopPropagation();
        editLink();
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        cancelled.current = true;
        draft.clear();
        onCancel();
        return;
      }
      if (event.key === "Enter" && (event.metaKey || event.ctrlKey)) {
        event.preventDefault();
        event.currentTarget.blur();
      }
    }}
    />
  </div>;
}
