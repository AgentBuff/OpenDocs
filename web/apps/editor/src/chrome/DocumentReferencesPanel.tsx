import { useEffect, useRef, useState } from "react";
import { Select } from "@open-office/ui";
import type { DocumentBlock, DocumentCommand, ReferenceDisplay } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { resolveDocumentReference } from "../interaction/documentReferences.js";
import "./document-references.css";

type ReferencesTab = "bookmark" | "caption" | "crossRef";

function formatBlockTargetLabel(block: DocumentBlock | undefined): string {
  if (!block) return "未选中段落";
  const snippet = block.content?.text?.trim().slice(0, 22);
  if (snippet) return snippet;
  switch (block.kind.type) {
    case "heading":
      return `标题 ${block.kind.level}`;
    case "paragraph":
      return "空白正文段落";
    case "table":
      return "表格";
    case "image":
      return "图片";
    case "code":
      return "代码块";
    case "quote":
      return "引用块";
    case "callout":
      return "高亮块";
    case "todo":
      return "待办事项";
    case "formula":
      return "公式块";
    case "divider":
      return "分隔线";
    default:
      return "文档内容块";
  }
}

export function DocumentReferencesPanel({
  session,
  focus,
  onClose,
}: {
  focus?: { kind: "bookmark" | "caption" } | null;
  session: BlockSessionApi;
  onClose: () => void;
}) {
  const model = session.readDocumentModel();
  const [tab, setTab] = useState<ReferencesTab>(focus?.kind === "caption" ? "caption" : "bookmark");
  const [name, setName] = useState("");
  const [customLabel, setLabel] = useState<string | null>(null);
  const [chapterLevel, setChapterLevel] = useState(0);
  const [separator, setSeparator] = useState("-");
  const [hideLabel, setHideLabel] = useState(false);
  const [above, setAbove] = useState(false);
  const [captionText, setCaptionText] = useState("");
  const [targetId, setTargetId] = useState("");
  const [display, setDisplay] = useState<ReferenceDisplay>("labelAndNumber");
  const [error, setError] = useState("");
  const [notice, setNotice] = useState("");
  const nameInput = useRef<HTMLInputElement>(null);
  const captionInput = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (!focus) return;
    setTab(focus.kind);
    requestAnimationFrame(() => {
      (focus.kind === "bookmark" ? nameInput : captionInput).current?.focus();
    });
  }, [focus]);

  if (!model) return null;

  const active = model.blocks.find((block) => block.id === session.state.activeBlockId) ?? model.blocks[0];
  const label = customLabel ?? (active?.kind.type === "table" ? "表" : "图");
  const locate = (id: string) => {
    session.setActiveBlock(id);
    requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" }));
  };
  const apply = (commands: DocumentCommand[], successMessage?: string) => {
    const applied = session.applyReferenceCommands(commands);
    setError(applied ? "" : "操作失败，请查看文档提示。");
    setNotice(applied && successMessage ? successMessage : "");
    return applied;
  };
  const insert = (kind: "caption" | "reference") => {
    if (!active) return;
    if (kind === "caption" && !label.trim()) {
      setError("请输入题注标签。");
      return;
    }
    if (kind === "reference" && !resolveDocumentReference(model, targetId, display)) {
      setError("请选择有效的引用目标。");
      return;
    }
    const blockId = `block-${crypto.randomUUID()}`;
    const id = crypto.randomUUID();
    const block: DocumentBlock = {
      id: blockId,
      kind: { type: "paragraph" },
      data: { type: "none" },
      children: [],
      presentation: { ...active.presentation, list: null, outlineLevel: 0, pageBreakBefore: false },
      content: { text: kind === "caption" ? captionText : "参见", runs: [] },
    };
    const parent = model.blocks.find((item) => item.children.includes(active.id));
    const siblings = parent?.children ?? model.root;
    const before = kind === "caption" && above;
    const section = before ? model.pageSemantics.sections.findIndex(s => s.startBlockId === active.id) : -1;
    const inserted = apply(
      [
        { type: "insertBlock", block, parentId: parent?.id ?? null, index: siblings.indexOf(active.id) + (before ? 0 : 1) },
        ...(section < 0 ? [] : [{ type: "upsertSection" as const, index: section, section: { ...model.pageSemantics.sections[section], startBlockId: blockId } }]),
        kind === "caption"
          ? { type: "upsertCaption", caption: { id, blockId, targetBlockId: active.id, label: label.trim(),
            ...(chapterLevel ? { chapterLevel, chapterSeparator: separator } : {}), ...(hideLabel ? { hideLabel } : {}) } }
          : { type: "upsertCrossReference", reference: { id, blockId, targetId, display } },
      ],
      kind === "caption" ? "已插入自动题注" : "已插入交叉引用",
    );
    if (inserted) {
      if (kind === "caption") setCaptionText("");
      session.setActiveBlock(blockId);
    }
  };

  const refTargets = [
    ...model.references.bookmarks.map((item) => ({ id: item.id, text: `书签：${item.name}` })),
    ...model.references.captions.map((item) => ({
      id: item.id,
      text: resolveDocumentReference(model, item.id, "labelAndNumber")?.text ?? "题注目标已删除",
    })),
  ];

  return (
    <aside className="doc-side-drawer document-references" aria-label="书签与引用">
      <header className="doc-side-drawer__head">
        <strong>书签与引用</strong>
        <button type="button" className="doc-side-drawer__close" aria-label="关闭书签与引用" onClick={onClose}>×</button>
      </header>

      <div className="doc-side-drawer__context">
        <span>当前位置</span>
        <strong>{formatBlockTargetLabel(active)}</strong>
      </div>

      <div className="doc-side-drawer__tabs" role="tablist" aria-label="书签与引用分页">
        <button
          type="button"
          role="tab"
          aria-selected={tab === "bookmark"}
          className={`doc-side-drawer__tab${tab === "bookmark" ? " is-active" : ""}`}
          onClick={() => setTab("bookmark")}
        >
          书签{model.references.bookmarks.length > 0 ? ` (${model.references.bookmarks.length})` : ""}
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === "caption"}
          className={`doc-side-drawer__tab${tab === "caption" ? " is-active" : ""}`}
          onClick={() => setTab("caption")}
        >
          题注{model.references.captions.length > 0 ? ` (${model.references.captions.length})` : ""}
        </button>
        <button
          type="button"
          role="tab"
          aria-selected={tab === "crossRef"}
          className={`doc-side-drawer__tab${tab === "crossRef" ? " is-active" : ""}`}
          onClick={() => setTab("crossRef")}
        >
          引用{model.references.crossReferences.length > 0 ? ` (${model.references.crossReferences.length})` : ""}
        </button>
      </div>

      <div className="doc-side-drawer__body">
        {tab === "bookmark" && (
          <>
            <div className="doc-side-drawer__card">
              <label className="doc-side-drawer__field">
                <span>书签名称</span>
                <input
                  ref={nameInput}
                  value={name}
                  placeholder="例如：项目结论、关键指标"
                  onChange={(event) => setName(event.target.value)}
                />
              </label>
              <button
                type="button"
                className="doc-side-drawer__primary-btn"
                disabled={!active || !name.trim()}
                onClick={() => {
                  if (!active) return;
                  if (apply([{ type: "upsertBookmark", bookmark: { id: crypto.randomUUID(), name: name.trim(), blockId: active.id } }], "已添加书签")) {
                    setName("");
                  }
                }}
              >
                添加书签
              </button>
            </div>

            {model.references.bookmarks.length === 0 ? (
              <p className="doc-side-drawer__empty">暂无书签，添加后可用于快速跳转和超链接。</p>
            ) : (
              <div className="doc-side-drawer__list">
                {model.references.bookmarks.map((item) => (
                  <div className="doc-side-drawer__row-item" key={item.id}>
                    <button
                      type="button"
                      className="doc-side-drawer__row-link"
                      disabled={!model.blocks.some((block) => block.id === item.blockId)}
                      onClick={() => locate(item.blockId)}
                    >
                      {item.name}
                    </button>
                    <button
                      type="button"
                      className="doc-side-drawer__mini-btn is-danger"
                      aria-label={`删除书签 ${item.name}`}
                      onClick={() => apply([{ type: "deleteBookmark", id: item.id }])}
                    >
                      ×
                    </button>
                  </div>
                ))}
              </div>
            )}
          </>
        )}

        {tab === "caption" && (
          <>
            <div className="doc-side-drawer__card">
              <div className="doc-side-drawer__field-row">
                <label className="doc-side-drawer__field">
                  <span>标签前缀</span>
                  <input value={label} placeholder="图 / 表" onChange={(event) => setLabel(event.target.value)} />
                </label>
                <label className="doc-side-drawer__field">
                  <span>题注说明</span>
                  <input ref={captionInput} value={captionText} placeholder="可选文字说明" onChange={(event) => setCaptionText(event.target.value)} />
                </label>
              </div>
              <div className="doc-side-drawer__field-row">
                <label className="doc-side-drawer__field">题注位置
                  <select aria-label="题注位置" value={above ? "above" : "below"} onChange={e => setAbove(e.target.value === "above")}>
                    <option value="below">对象下方</option><option value="above">对象上方</option>
                  </select>
                </label>
                <label className="doc-side-drawer__field">章节编号
                  <select aria-label="章节编号" value={chapterLevel} onChange={e => setChapterLevel(Number(e.target.value))}>
                    <option value={0}>不包含</option>
                    {Array.from({length:9},(_,i) => <option key={i} value={i+1}>标题 {i+1}</option>)}
                  </select>
                </label>
              </div>
              {!!chapterLevel && <label className="doc-side-drawer__field">章节分隔符
                <select aria-label="章节分隔符" value={separator} onChange={e => setSeparator(e.target.value)}>
                  {["-", ".", ":", "—", "–"].map(s => <option key={s} value={s}>1{s}1</option>)}
                </select>
              </label>}
              <label><input type="checkbox" checked={hideLabel} onChange={e => setHideLabel(e.target.checked)} />隐藏标签</label>
              <p className="doc-side-drawer__hint">{chapterLevel ? "按标题顺序逐章重新编号。尚未出现的标题级别用 0 表示。" : "同标签题注按正文顺序自动编号。"}</p>
              <button type="button" className="doc-side-drawer__primary-btn" disabled={!active} onClick={() => insert("caption")}>
                插入题注
              </button>
            </div>

            {model.references.captions.length === 0 ? (
              <p className="doc-side-drawer__empty">暂无自动题注，适用于为图表自动编号。</p>
            ) : (
              <div className="doc-side-drawer__list">
                {model.references.captions.map((item) => (
                  <div className="doc-side-drawer__row-item" key={item.id}>
                    <button type="button" className="doc-side-drawer__row-link" onClick={() => locate(item.blockId)}>
                      {resolveDocumentReference(model, item.id, "labelAndNumber")?.text ?? "题注目标已删除"}
                    </button>
                    <button
                      type="button"
                      className="doc-side-drawer__mini-btn is-danger"
                      aria-label={`删除题注 ${item.id}`}
                      onClick={() => apply([
                        { type: "deleteCaption", id: item.id },
                        ...(model.blocks.some((block) => block.id === item.blockId) ? [{ type: "deleteBlock" as const, blockId: item.blockId }] : []),
                      ])}
                    >
                      ×
                    </button>
                  </div>
                ))}
              </div>
            )}
          </>
        )}

        {tab === "crossRef" && (
          <>
            <div className="doc-side-drawer__card">
              <label className="doc-side-drawer__field">
                <span>引用目标</span>
                <Select size="sm" aria-label="引用目标" value={targetId} onChange={(event) => setTargetId(event.target.value)}>
                  <option value="">请选择书签或题注</option>
                  {refTargets.map((item) => <option key={item.id} value={item.id}>{item.text}</option>)}
                </Select>
              </label>
              <label className="doc-side-drawer__field">
                <span>显示格式</span>
                <Select size="sm" aria-label="显示内容" value={display} onChange={(event) => setDisplay(event.target.value as ReferenceDisplay)}>
                  <option value="labelAndNumber">标签与编号</option>
                  <option value="number">仅编号</option>
                  <option value="text">目标文字</option>
                </Select>
              </label>
              <button type="button" className="doc-side-drawer__primary-btn" disabled={!targetId || !active} onClick={() => insert("reference")}>
                插入交叉引用
              </button>
            </div>

            {model.references.crossReferences.length === 0 ? (
              <p className="doc-side-drawer__empty">暂无交叉引用，可引用已创建的书签或题注。</p>
            ) : (
              <div className="doc-side-drawer__list">
                {model.references.crossReferences.map((item) => (
                  <div className="doc-side-drawer__row-item" key={item.id}>
                    <button type="button" className="doc-side-drawer__row-link" onClick={() => locate(item.blockId)}>
                      {resolveDocumentReference(model, item.targetId, item.display)?.text ?? "引用目标已删除"}
                    </button>
                    <button
                      type="button"
                      className="doc-side-drawer__mini-btn is-danger"
                      aria-label={`删除引用 ${item.id}`}
                      onClick={() => apply([
                        { type: "deleteCrossReference", id: item.id },
                        ...(model.blocks.some((block) => block.id === item.blockId) ? [{ type: "deleteBlock" as const, blockId: item.blockId }] : []),
                      ])}
                    >
                      ×
                    </button>
                  </div>
                ))}
              </div>
            )}
          </>
        )}

        {notice && <p role="status" className="doc-side-drawer__status">{notice}</p>}
        {error && <p role="alert" className="doc-side-drawer__error">{error}</p>}
      </div>
    </aside>
  );
}
