import { useCallback, useLayoutEffect, useRef, useState, type KeyboardEvent } from "react";
import type { InlineStylePatch, RichText, TextRange } from "@open-office/schema/artifact";

import { richTextFromHtml, richTextToDom } from "../blocks/richText.js";
import { applyDomTextSelection, readDomTextSelection } from "../interaction/domSelection.js";
import { preserveTextRuns } from "../typography/preserve-text-runs.js";
import { useArtifactInputDraft } from "../runtime/artifactInputDrafts.js";

const INLINE_TEXT_COLORS = ["#1d2129", "#ffffff", "#2458d3", "#e53935", "#00a870", "#ff7d00", "#722ed1"] as const;

export function MindmapRichTextEditor({ nodeId, content, disabled, patchDisabled, onCommit, onPatch, onCancel }: {
  nodeId: string;
  content: RichText;
  disabled: boolean;
  patchDisabled: boolean;
  onCommit: (content: RichText) => boolean | Promise<boolean>;
  onPatch: (draft: RichText, range: TextRange, patch: InlineStylePatch) => boolean | Promise<boolean>;
  onCancel: () => void;
}) {
  const persisted = useArtifactInputDraft(`mindmap:${nodeId}`, content, isRichInputDraft);
  const editorRef = useRef<HTMLDivElement>(null);
  const draftRef = useRef(content);
  const selectionRef = useRef<TextRange>({ start: 0, end: [...content.text].length });
  const composingRef = useRef(false);
  const blurredRef = useRef(false);
  const cancelledRef = useRef(false);
  const [selectionVersion, setSelectionVersion] = useState(0);
  const [colorMenuOpen, setColorMenuOpen] = useState(false);

  useLayoutEffect(() => {
    const editor = editorRef.current;
    if (!editor || composingRef.current) return;
    if (editor.childNodes.length && JSON.stringify(draftRef.current) === JSON.stringify(persisted.value)) return;
    draftRef.current = persisted.value;
    editor.replaceChildren(richTextToDom(persisted.value));
    editor.focus();
    applyDomTextSelection(editor, selectionRef.current);
  }, [persisted.value, nodeId]);

  const readSelection = useCallback(() => {
    const editor = editorRef.current;
    const selection = editor ? readDomTextSelection(editor, nodeId)?.range : null;
    if (selection) selectionRef.current = selection;
    setSelectionVersion((value) => value + 1);
    return selectionRef.current;
  }, [nodeId]);

  const commit = useCallback((force = false) => {
    if (cancelledRef.current || (persisted.conflicted && !force)) return;
    const value = draftRef.current;
    void Promise.resolve(onCommit(normalizeNodeText(value))).then((accepted) => {
      if (accepted) persisted.clearIf(value);
    });
  }, [onCommit, persisted]);

  const patch = (field: "bold" | "italic" | "underline" | "strikethrough") => {
    const range = readSelection();
    if (range.start === range.end) return;
    const active = rangeHasStyle(draftRef.current, range, field);
    if (persisted.conflicted) return;
    const value = draftRef.current;
    void Promise.resolve(onPatch(value, range, { [field]: !active })).then((accepted) => {
      if (accepted) persisted.clearIf(value);
    });
  };

  const patchColor = (hex: string) => {
    const range = readSelection();
    if (range.start === range.end || persisted.conflicted) return;
    const value = draftRef.current;
    setColorMenuOpen(false);
    void Promise.resolve(onPatch(value, range, { color: hex })).then((accepted) => {
      if (accepted) persisted.clearIf(value);
    });
  };

  const noRange = selectionRef.current.start === selectionRef.current.end;

  return (
    <div className="mindmap-rich-editor" onPointerDown={(event) => event.stopPropagation()}>
      {persisted.conflicted && (
        <div role="alert" className="mindmap-rich-editor__alert">
          远端主题文字已变化，你的输入草稿仍保留。
          <button type="button" onPointerDown={(event) => event.preventDefault()} onClick={() => { persisted.acceptRemoteBaseline(); commit(true); }}>保留我的输入</button>
          <button type="button" onPointerDown={(event) => event.preventDefault()} onClick={() => { persisted.clear(); onCancel(); }}>使用远端文字</button>
        </div>
      )}
      {persisted.warning && <div role="alert">{persisted.warning}</div>}
      <div className="mindmap-rich-editor__toolbar" role="toolbar" aria-label="所选主题文字格式">
        {(["bold", "italic", "underline", "strikethrough"] as const).map((field) => (
          <button
            key={field}
            type="button"
            aria-label={
              field === "bold"
                ? "加粗所选主题文字"
                : field === "italic"
                  ? "倾斜所选主题文字"
                  : field === "underline"
                    ? "为所选主题文字添加下划线"
                    : "为所选主题文字添加删除线"
            }
            aria-pressed={rangeHasStyle(draftRef.current, selectionRef.current, field)}
            disabled={patchDisabled || noRange}
            onPointerDown={(event) => event.preventDefault()}
            onClick={() => patch(field)}
          >
            {field === "bold" ? <b>B</b> : field === "italic" ? <i>I</i> : field === "underline" ? <u>U</u> : <s>S</s>}
          </button>
        ))}
        <span className="mindmap-rich-editor__color-wrap">
          <button
            type="button"
            aria-label="所选文字颜色"
            disabled={patchDisabled || noRange}
            onPointerDown={(event) => event.preventDefault()}
            onClick={() => setColorMenuOpen((v) => !v)}
          >
            <span className="mindmap-rich-editor__color-a">A</span>
          </button>
          {colorMenuOpen && (
            <div className="mindmap-rich-editor__palette" onPointerDown={(event) => event.preventDefault()}>
              {INLINE_TEXT_COLORS.map((hex) => (
                <button
                  key={hex}
                  type="button"
                  aria-label={`行内文字颜色 ${hex}`}
                  style={{ background: hex }}
                  onClick={() => patchColor(hex)}
                />
              ))}
            </div>
          )}
        </span>
      </div>
      <div
        ref={editorRef}
        className="mindmap-rich-editor__content"
        contentEditable={!disabled}
        suppressContentEditableWarning
        role="textbox"
        aria-label="主题文字"
        aria-multiline="false"
        data-selection-version={selectionVersion}
        onInput={(event) => {
          const parsed = richTextFromHtml(event.currentTarget);
          draftRef.current = parsed.runs.every((run) => isDefaultStyle(run.style))
            ? preserveTextRuns(draftRef.current, parsed.text)
            : parsed;
          persisted.update(draftRef.current);
          readSelection();
        }}
        onSelect={readSelection}
        onKeyUp={readSelection}
        onPointerUp={readSelection}
        onCompositionStart={() => { composingRef.current = true; blurredRef.current = false; }}
        onCompositionEnd={(event) => {
          composingRef.current = false;
          const parsed = richTextFromHtml(event.currentTarget);
          draftRef.current = parsed.runs.every((run) => isDefaultStyle(run.style))
            ? preserveTextRuns(draftRef.current, parsed.text)
            : parsed;
          persisted.update(draftRef.current);
          readSelection();
          if (blurredRef.current) commit();
        }}
        onBlur={(event) => {
          if (event.currentTarget.parentElement?.contains(event.relatedTarget as Node | null)) return;
          blurredRef.current = true;
          if (!composingRef.current) commit();
        }}
        onKeyDown={(event: KeyboardEvent<HTMLDivElement>) => {
          if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
          if (event.key === "Enter") { event.preventDefault(); event.currentTarget.blur(); }
          if (event.key === "Escape") {
            event.preventDefault();
            cancelledRef.current = true;
            persisted.clear();
            onCancel();
          }
        }}
      />
    </div>
  );
}

function normalizeNodeText(content: RichText): RichText {
  return content.text.trim() ? content : { text: "未命名主题", runs: [] };
}

function rangeHasStyle(content: RichText, range: TextRange, field: "bold" | "italic" | "underline" | "strikethrough"): boolean {
  if (range.start === range.end || !content.text) return false;
  const length = [...content.text].length;
  const runs = content.runs.length ? content.runs : [{ start: 0, end: length, style: emptyStyle() }];
  const selected = runs.filter((run) => run.start < range.end && run.end > range.start);
  return selected.length > 0 && selected.every((run) => run.style[field]);
}

function emptyStyle() {
  return { bold: false, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null } as const;
}

function isDefaultStyle(style: RichText["runs"][number]["style"]): boolean {
  return !style.bold && !style.italic && !style.underline && !style.strikethrough
    && style.fontFamily === null && style.fontSize === null && style.color === null
    && style.highlight === null && style.verticalAlign === null;
}

function isRichInputDraft(value: unknown): value is RichText {
  if (!value || typeof value !== "object") return false;
  const item = value as RichText;
  if (typeof item.text !== "string" || !Array.isArray(item.runs)) return false;
  const length = [...item.text].length;
  return item.runs.every((run) => run && Number.isInteger(run.start) && Number.isInteger(run.end) && run.start >= 0 && run.end >= run.start && run.end <= length && run.style && typeof run.style === "object");
}
