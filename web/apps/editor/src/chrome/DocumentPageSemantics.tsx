import { useEffect, useMemo, useRef, useState } from "react";

import { DocumentSectionSettings, type BandFocus } from "./DocumentSectionSettings.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import "./document-references.css";

export type PageSemanticsTab = "headerFooter" | "notes";

export function DocumentPageSemantics({
  session,
  revision,
  initialTab = "headerFooter",
  noteTarget,
  bandFocus,
  onClose,
}: {
  session: BlockSessionApi;
  revision: number;
  initialTab?: PageSemanticsTab;
  bandFocus?: BandFocus;
  noteTarget?: { kind: "footnote" | "endnote"; id: string } | null;
  onClose: () => void;
}) {
  const readPrintProjection = session.printProjection;
  const projection = useMemo(() => readPrintProjection(), [revision, readPrintProjection]);
  const roots = session.projection.getStructureSnapshot().root;
  let activeRoot = session.state.activeBlockId ?? roots[0];
  while (activeRoot && !roots.includes(activeRoot)) {
    const parent = session.projection.findLocation(activeRoot)?.parentId;
    if (!parent) { activeRoot = roots[0]; break; }
    activeRoot = parent;
  }
  const sectionIndex = Math.max(0, projection?.sections.findIndex((item) => item.rootBlockIds.includes(activeRoot ?? "")) ?? 0);
  const section = projection?.sections[sectionIndex];
  const [tab, setTab] = useState<PageSemanticsTab>(initialTab);
  const [noteKind, setNoteKind] = useState<"footnote" | "endnote">("footnote");
  const [noteText, setNoteText] = useState("");
  const [editingNote, setEditingNote] = useState<{ kind: "footnote" | "endnote"; id: string; text: string } | null>(null);
  const [statusMessage, setStatusMessage] = useState("");

  const activeNote = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    setTab(initialTab);
    if (noteTarget) setNoteKind(noteTarget.kind);
  }, [initialTab, noteTarget, bandFocus]);

  useEffect(() => {
    if (tab === "notes" && noteTarget) activeNote.current?.scrollIntoView({ block: "nearest" });
  }, [tab, noteTarget]);

  if (!projection || !activeRoot || !section) return null;

  const totalNotes = projection.footnotes.length + projection.endnotes.length;

  const locateBlock = (blockId: string) => {
    session.setActiveBlock(blockId);
    requestAnimationFrame(() => {
      document.querySelector(`[data-block-id="${CSS.escape(blockId)}"]`)?.scrollIntoView({ block: "center" });
    });
  };

  const addNote = (kind: "footnote" | "endnote") => {
    const content = noteText.trim();
    if (!content) return;
    const activeCandidate = session.projection.getBlock(activeRoot);
    const targetId = activeCandidate?.content
      ? activeRoot
      : roots.find((blockId) => Boolean(session.projection.getBlock(blockId)?.content));
    if (!targetId) {
      setStatusMessage("文档中暂无可挂载注释的正文段落。");
      return;
    }
    session.upsertNote(kind, {
      id: `${kind}-${crypto.randomUUID()}`,
      anchor: { blockId: targetId, rowId: null, cellId: null, start: 0, end: 0 },
      content: [{ text: content, runs: [] }],
    });
    setNoteText("");
    setStatusMessage(kind === "footnote" ? "已添加脚注" : "已添加尾注");
  };

  const commitEditedNote = () => {
    if (!editingNote) return;
    const list = editingNote.kind === "footnote" ? projection.footnotes : projection.endnotes;
    const existing = list.find((item) => item.id === editingNote.id);
    const trimmed = editingNote.text.trim();
    if (existing && trimmed) {
      session.upsertNote(editingNote.kind, {
        ...existing,
        content: [{ text: trimmed, runs: [] }],
      });
      setStatusMessage("已更新注释内容");
    }
    setEditingNote(null);
  };

  return (
    <aside className="doc-side-drawer document-page-semantics" aria-label="页眉页脚与注释">
      <header className="doc-side-drawer__head">
        <div className="doc-side-drawer__title-group">
          <strong>页眉页脚与注释</strong>
          {totalNotes > 0 && <span className="doc-side-drawer__pill">{totalNotes}</span>}
        </div>
        <button type="button" className="doc-side-drawer__close" aria-label="关闭页眉页脚与注释" onClick={onClose}>×</button>
      </header>

      <div className="doc-side-drawer__tabs" role="tablist" aria-label="页眉页脚与注释分页">
        <button
          type="button"
          role="tab"
          aria-selected={tab === "headerFooter"}
          className={`doc-side-drawer__tab${tab === "headerFooter" ? " is-active" : ""}`}
          onClick={() => setTab("headerFooter")}
        >
          页眉与页脚
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === "notes"}
          className={`doc-side-drawer__tab${tab === "notes" ? " is-active" : ""}`}
          onClick={() => setTab("notes")}
        >
          脚注与尾注{totalNotes > 0 ? ` (${totalNotes})` : ""}
        </button>
      </div>

      <div className="doc-side-drawer__body">
        <div hidden={tab !== "headerFooter"}>
          <DocumentSectionSettings session={session} sections={projection.sections} index={sectionIndex}
            activeRoot={activeRoot} focus={bandFocus} locate={locateBlock} />
        </div>
        {tab === "notes" && (
          <>
            <div className="doc-side-drawer__card">
              <div className="doc-side-drawer__subtabs" role="radiogroup" aria-label="注释类型">
                <button
                  type="button"
                  role="radio"
                  aria-checked={noteKind === "footnote"}
                  className={noteKind === "footnote" ? "is-active" : ""}
                  onClick={() => setNoteKind("footnote")}
                >
                  脚注（页底）
                </button>
                <button
                  type="button"
                  role="radio"
                  aria-checked={noteKind === "endnote"}
                  className={noteKind === "endnote" ? "is-active" : ""}
                  onClick={() => setNoteKind("endnote")}
                >
                  尾注（文末）
                </button>
              </div>
              <label className="doc-side-drawer__field">
                <span>注释内容</span>
                <textarea
                  value={noteText}
                  placeholder={noteKind === "footnote" ? "输入补充说明或术语解释…" : "输入参考文献或来源出处…"}
                  onChange={(event) => setNoteText(event.target.value)}
                  rows={3}
                />
              </label>
              <button
                className="doc-side-drawer__primary-btn"
                type="button"
                disabled={!noteText.trim()}
                onClick={() => addNote(noteKind)}
              >
                {noteKind === "footnote" ? "添加脚注" : "添加尾注"}
              </button>
            </div>

            {totalNotes === 0 ? (
              <p className="doc-side-drawer__empty">当前文档暂无脚注或尾注，可在上方添加。</p>
            ) : (
              [{ label: "脚注", kind: "footnote" as const, notes: projection.footnotes }, { label: "尾注", kind: "endnote" as const, notes: projection.endnotes }].map((group) => group.notes.length > 0 && (
                <section className="doc-side-drawer__section" key={group.kind}>
                  <div className="doc-side-drawer__section-head">
                    <span>{group.label}</span>
                    <small>{group.notes.length} 条</small>
                  </div>
                  <div className="doc-side-drawer__list">
                    {group.notes.map((note, idx) => {
                      const text = note.content.map((item) => item.text).join(" ");
                      const current = noteTarget?.kind === group.kind && noteTarget.id === note.id;
                      const isEditing = editingNote?.id === note.id && editingNote.kind === group.kind;
                      return (
                        <div className="doc-side-drawer__item" key={note.id}>
                          <div className="doc-side-drawer__item-head">
                            <button
                              type="button"
                              className="doc-side-drawer__badge-btn"
                              ref={current ? activeNote : undefined}
                              aria-current={current ? "location" : undefined}
                              title="点击定位到正文位置"
                              onClick={() => locateBlock(note.anchor.blockId)}
                            >
                              {group.label} {idx + 1}
                            </button>
                            <div className="doc-side-drawer__item-ops">
                              {!isEditing && (
                                <button
                                  type="button"
                                  className="doc-side-drawer__mini-btn"
                                  onClick={() => setEditingNote({ kind: group.kind, id: note.id, text })}
                                >
                                  编辑
                                </button>
                              )}
                              <button
                                type="button"
                                className="doc-side-drawer__mini-btn is-danger"
                                aria-label={`删除${group.label}`}
                                onClick={() => session.deleteNote(group.kind, note.id)}
                              >
                                ×
                              </button>
                            </div>
                          </div>
                          {isEditing ? (
                            <div className="doc-side-drawer__edit-box">
                              <textarea
                                autoFocus
                                rows={2}
                                value={editingNote.text}
                                onChange={(e) => setEditingNote({ ...editingNote, text: e.target.value })}
                              />
                              <div className="doc-side-drawer__edit-actions">
                                <button type="button" className="doc-side-drawer__ghost-btn" onClick={() => setEditingNote(null)}>取消</button>
                                <button type="button" className="doc-side-drawer__primary-btn" onClick={commitEditedNote}>保存</button>
                              </div>
                            </div>
                          ) : (
                            <p className="doc-side-drawer__item-text">{text}</p>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </section>
              ))
            )}
          </>
        )}

        {tab === "notes" && statusMessage && <p role="status" className="doc-side-drawer__status">{statusMessage}</p>}
      </div>
    </aside>
  );
}
