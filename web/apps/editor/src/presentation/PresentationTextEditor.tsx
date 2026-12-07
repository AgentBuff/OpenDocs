import { useCallback, useEffect, useRef, useState } from "react";
import { parsePresentationV5ProjectedNode, type PresentationV5Node, type PresentationV5RichText, type PresentationV5TextStyle } from "@open-office/schema";
import { useArtifactInputDraft } from "../runtime/artifactInputDrafts.js";

import { patchPresentationParagraphRange, patchPresentationTextRange, preservePresentationText, presentationRangeStyle, presentationTextStyle } from "./PresentationRichText.js";

export function PresentationTextEditor({ node, body: initialBody, pointScale, onSave, onCancel }: {
  pointScale: number;
  node: PresentationV5Node;
  body: PresentationV5RichText;
  onSave: (node: PresentationV5Node, body: PresentationV5RichText) => boolean | Promise<boolean>;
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
  const [, setSelectionVersion] = useState(0);
  const bodyRef = useRef(initialBody);
  const editorRef = useRef<HTMLTextAreaElement>(null);
  const selection = useRef({ start: 0, end: [...initialBody.text].length });
  const composing = useRef(false);
  const blurred = useRef(false);
  const cancelled = useRef(false);

  useEffect(() => {
    if (JSON.stringify(bodyRef.current) === JSON.stringify(draft.value)) return;
    setBody(draft.value);
    bodyRef.current = draft.value;
    selection.current = { start: 0, end: [...draft.value.text].length };
  }, [draft.value, node.id]);

  const commit = useCallback((force = false) => {
    if (cancelled.current || (draft.conflicted && !force)) return;
    const value = bodyRef.current;
    void Promise.resolve(onSave(node, value)).then(accepted => { if (accepted) draft.clearIf(value); });
  }, [node, onSave, draft]);

  const syncSelection = () => {
    const editor = editorRef.current;
    if (!editor) return selection.current;
    selection.current = {
      start: [...editor.value.slice(0, editor.selectionStart)].length,
      end: [...editor.value.slice(0, editor.selectionEnd)].length,
    };
    return selection.current;
  };
  const applyStyle = (patch: Partial<PresentationV5TextStyle>) => {
    syncSelection();
    const next = patchPresentationTextRange(bodyRef.current, selection.current.start, selection.current.end, patch);
    bodyRef.current = next;
    setBody(next);
    draft.update(next);
  };

  const applyParagraph = (patch: Parameters<typeof patchPresentationParagraphRange>[3]) => {
    syncSelection();
    const next = patchPresentationParagraphRange(bodyRef.current, selection.current.start, selection.current.end, patch);
    bodyRef.current = next;
    setBody(next);
    draft.update(next);
  };
  const selectedStyle = presentationRangeStyle(body, selection.current.start, selection.current.end);
  const selectedParagraph = body.paragraphs.find((paragraph) => paragraph.start <= selection.current.start && selection.current.start <= paragraph.end);

  return <div className="presentation-studio__text-edit-surface" onPointerDown={(event) => event.stopPropagation()}>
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
          syncSelection();
          const current = presentationRangeStyle(bodyRef.current, selection.current.start, selection.current.end);
          applyStyle({ [property]: !current[property] });
        }}
      >{property === "bold" ? "B" : property === "italic" ? "I" : "U"}</button>)}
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
        node.kind.type === "text" ? node.kind.data.frame.body.runs[0]?.style : undefined,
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
      setSelectionVersion((current) => current + 1);
    }}
    onChange={(event) => {
      const next = preservePresentationText(bodyRef.current, event.currentTarget.value);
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
    onBlur={() => {
      blurred.current = true;
      if (!composing.current) commit();
    }}
    onKeyDown={(event) => {
      if (composing.current || event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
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
