import { useParagraphTabs } from "./paragraphTabs.js";
import {paragraphGapCss,lineHeightCss,mixedSpacing,OMIT_BEFORE,OMIT_AFTER} from "./paragraphLayout.js";
import { ReferenceAdornment } from "../interaction/documentReferences.js";
import { memo, useCallback, useContext, useMemo, useRef, useState } from "react";
import type { CSSProperties, KeyboardEvent } from "react";
import { DocumentContextMenuContext } from "../interaction/DocumentContextMenuContext.js";

import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { listLabel, markerStyle } from "./listMarkers.js";
import { useBlockProjection, useListOrdinal, useGapMask } from "../store/blockProjectionStore.js";
import type { BlockProjectionStore } from "../store/blockProjectionStore.js";
import { BlockContextMenu } from "./BlockContextMenu.js";
import { BlockGutter } from "./BlockGutter.js";
import { LinkBlockControls } from "./LinkBlockControls.js";
import type { InteractionStore } from "../interaction/interactionStore.js";
import { useEditorSelection } from "../interaction/interactionStore.js";
import { useTextSurface } from "./useTextSurface.js";
import { continueAfterBlock } from "./behaviors/blockContinuation.js";
import { createContentBehavior } from "./behaviors/contentBehavior.js";
import { createGutterActions } from "./behaviors/gutterActions.js";
import { useBlockContextMenu } from "./behaviors/useBlockContextMenu.js";
import type { TableSelection } from "./table/model.js";
import { readDomTextSelection } from "../interaction/domSelection.js";
import {
  contentClassName,
  contentPlaceholder,
  type BlockRegistry,
} from "./registry.js";

interface BlockNodeProps {
  blockId: string;
  store: BlockProjectionStore;
  registry: BlockRegistry;
  session: BlockSessionApi;
  sessionKey: string;
  interaction: InteractionStore;
  activeBlockId: string | null;
  depth: number;
  markdownEnabled?: boolean;
}

/**
 * Product-level block view. It owns interaction wiring, while the registry
 * owns block-kind rendering. The document engine remains behind session APIs.
 */
function BlockNodeImpl({
  blockId,
  store,
  registry,
  session,
  sessionKey,
  interaction,
  activeBlockId,
  depth,
  markdownEnabled = true,
}: BlockNodeProps) {
  const documentMenus = useContext(DocumentContextMenuContext);
  const block = useBlockProjection(store, blockId);
  const ordinal = useListOrdinal(store, blockId);
  const gaps = useGapMask(store, blockId);
  const contentRef = useRef<HTMLDivElement>(null!);
  const composingRef = useRef(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const [dropPosition, setDropPosition] = useState<"before" | "after" | null>(null);
  const interactionSelection = useEditorSelection(interaction);
  const focused = activeBlockId === blockId;
  const activeListType = block?.presentation.list?.kind === "ordered" || block?.presentation.list?.kind === "bullet"
    ? block.presentation.list.kind
    : null;
  const { contextMenu, setContextMenu, openContextMenu, copySelection, cutSelection, pasteSelection, clearFormat, insertLink, openSettings } = useBlockContextMenu({ blockId, session, contentRef });

  useTextSurface(contentRef, composingRef,
    block && registry.resolve(block).key === "content" ? block.content : undefined, blockId, undefined, undefined, mixedSpacing(block?.presentation), block?.presentation.textAlignment);

  useParagraphTabs(contentRef, composingRef, block);
  const contentBehavior = useMemo(
    () => block ? createContentBehavior({ block, blockId, depth, session, markdownEnabled: markdownEnabled && !session.state.editingLocked }) : null,
    [block, blockId, depth, markdownEnabled, session],
  );

  const onInput = useCallback((typed: boolean) => {
    contentBehavior?.onInput(contentRef.current, typed && !composingRef.current);
    const selection = contentRef.current ? readDomTextSelection(contentRef.current, blockId) : null;
    if (selection) interaction.select(selection);
  }, [blockId, contentBehavior, interaction]);

  const onContentFocus = useCallback(() => {
    // `selectionchange` refines the caret offset immediately after this focus
    // event. This first transition makes focus deterministic even in browsers
    // that delay selectionchange until the next key press.
    interaction.select((contentRef.current ? readDomTextSelection(contentRef.current, blockId) : null) ?? {
      kind: "text",
      blockId,
      range: { start: 0, end: 0 },
      affinity: "forward",
    });
    session.setActiveBlock(blockId);
  }, [blockId, interaction, session]);

  const onSelectObject = useCallback(() => {
    const objectType = block?.kind.type;
    if (objectType !== "image" && objectType !== "attachment" && objectType !== "code" && objectType !== "extension") return;
    interaction.select({ kind: "object", blockId, objectType });
    session.setActiveBlock(blockId);
  }, [blockId, block?.kind.type, interaction, session]);

  const onTableSelection = useCallback((tableSelection: TableSelection | null) => {
    const currentBlock = store.getBlock(blockId);
    if (!currentBlock) return;
    registry.resolve(currentBlock).behavior?.tableSelection?.(tableSelection, {
      block: currentBlock,
      blockId,
      session,
      interaction,
    });
  }, [blockId, interaction, registry, session, store]);

  const onKeyDown = useCallback((event: KeyboardEvent<HTMLDivElement>) => {
    contentBehavior?.onKeyDown(event);
  }, [contentBehavior]);

  if (!block) return null;

  const empty = !block.content?.text;
  const emptyTextBlock = empty && (block.kind.type === "paragraph" || block.kind.type === "heading");
  const definition = registry.resolve(block);
  const kindClass = definition.className?.(block) ?? contentClassName(block.kind);
  const align = block.presentation.align === "left"
    || block.presentation.align === "center"
    || block.presentation.align === "right"
    || block.presentation.align === "justify"
    ? block.presentation.align
    : undefined;
  const indentLevel = typeof block.presentation.indentStart === "number" && Number.isFinite(block.presentation.indentStart)
    ? Math.max(-20, Math.min(20, block.presentation.indentStart))
    : 0;
  // First-line and hanging indents are CSS `em` units applied as `text-indent`.
  // Both may coexist: the renderer sums them so a hanging indent inside an
  // indented block still projects the first line left of the block margin.
  const firstLineIndent = typeof block.presentation.firstLineIndent === "number" && Number.isFinite(block.presentation.firstLineIndent)
    ? Math.max(0, block.presentation.firstLineIndent)
    : 0;
  const hangingIndent = typeof block.presentation.hangingIndent === "number" && Number.isFinite(block.presentation.hangingIndent)
    ? Math.max(0, block.presentation.hangingIndent)
    : 0;
  const textIndent = firstLineIndent - hangingIndent;
  const lineHeight = block.presentation.lineHeight;
  const {spacingBefore,spacingAfter} = block.presentation;
  // Break-before / break-inside mirror the schema's pagination toggles so the
  // editor's paged print projection reads the same intent the user picked in
  // the paragraph dialog.
  const pageBreakBefore = block.presentation.pageBreakBefore === true;
  const keepLines = block.presentation.keepLines === true;
  const wordBreak = block.presentation.wordBreak === true;
  const blockStyle: CSSProperties | undefined = pageBreakBefore || keepLines || wordBreak
    ? {
        ...(pageBreakBefore ? { breakBefore: "page" as const } : {}),
        ...(keepLines ? { breakInside: "avoid" as const } : {}),
        ...(wordBreak ? { wordBreak: "break-all" as const, lineBreak: "anywhere" as const, ...(align === "justify" ? { textAlignLast: "justify" as const } : {}) } : {}),
      }
    : undefined;
  const listType = activeListType;
  const def = block.presentation.list?.levels?.[block.presentation.list.level];
  const marker = block.presentation.list ? listLabel(block.presentation.list, ordinal) : null;
  const Renderer = definition.renderer;
  const selected = definition.behavior?.selection === "object"
    ? interactionSelection.kind === "object" && interactionSelection.blockId === block.id
    : focused;

  return (
    <section
      className={`block-row block-row--${kindClass}${block.kind.type === "todo" && block.data.type === "todo" && block.data.data.checked ? " is-todo-done" : ""}${focused ? " is-focused" : ""}${menuOpen ? " is-menu-open" : ""}${dropPosition === "before" ? " is-drop-before" : dropPosition === "after" ? " is-drop-after" : ""}`}
      data-block-id={block.id}
      data-block-menu-open={menuOpen ? "true" : undefined}
      style={blockStyle}
      onContextMenu={openContextMenu}
      onCompositionStart={() => { composingRef.current = true; }}
      onCompositionEnd={() => { composingRef.current = false; }}
      onDragOver={(event) => {
        if (!event.dataTransfer.types.includes("application/x-oo-block-id")) return;
        event.preventDefault();
        event.dataTransfer.dropEffect = "move";
        const rect = event.currentTarget.getBoundingClientRect();
        setDropPosition(event.clientY < rect.top + rect.height / 2 ? "before" : "after");
      }}
      onDragLeave={() => setDropPosition(null)}
      onDrop={(event) => {
        const draggedId = event.dataTransfer.getData("application/x-oo-block-id");
        const position = dropPosition;
        setDropPosition(null);
        if (!draggedId || draggedId === block.id) return;
        event.preventDefault();
        const targetLocation = store.findLocation(block.id);
        const sourceLocation = store.findLocation(draggedId);
        if (!targetLocation || !sourceLocation) return;
        let nextIndex = targetLocation.index + (position === "after" ? 1 : 0);
        if (sourceLocation.parentId === targetLocation.parentId && sourceLocation.index < nextIndex) {
          nextIndex -= 1;
        }
        if (sourceLocation.parentId === targetLocation.parentId && sourceLocation.index === nextIndex) return;
        session.moveBlock(draggedId, targetLocation.parentId ?? null, nextIndex);
      }}
    >
      {pageBreakBefore && (
        <div className="block-page-break-banner" role="separator" aria-label="分页符">
          <span>分页符</span>
          <button
            type="button"
            className="block-page-break-banner__remove"
            onClick={() => session.setBlockPresentation(block.id, { pageBreakBefore: false })}
          >
            移除分页符
          </button>
        </div>
      )}
      <BlockGutter
        block={block}
        emptyTextBlock={emptyTextBlock}
        menuOpen={menuOpen}
        spacingBefore={gaps & OMIT_BEFORE ? 0 : paragraphGapCss(spacingBefore)}
        session={session}
        align={align === "justify" && wordBreak ? undefined : align}
        listType={listType}
        onMenuOpenChange={setMenuOpen}
        {...createGutterActions({ block, listType, session, closeMenu: () => setMenuOpen(false), openLinkBlock: documentMenus?.openLinkBlock })}
      />
      <div
        className="block-row__body"
        style={{
          lineHeight: typeof spacingBefore === "object" || typeof spacingAfter === "object" ? lineHeightCss(lineHeight) : undefined,
          marginLeft: def ? `min(65%, ${depth*20+def.indent/15}px)` : depth * 20 + indentLevel * 24,
          marginRight: typeof block.presentation.indentEnd === "number" ? block.presentation.indentEnd * 24 : undefined,
          paddingTop: gaps & OMIT_BEFORE ? 0 : spacingBefore ? paragraphGapCss(spacingBefore) : undefined,
          paddingBottom: gaps & OMIT_AFTER ? 0 : spacingAfter ? paragraphGapCss(spacingAfter) : undefined,
        }}
      >
        <div className={`block-row__content-shell${marker || def ? " block-row__content-shell--list" : ""}${menuOpen ? " is-menu-open" : ""}`}>
          {(marker || def) && <span style={def ? markerStyle(def) : undefined} className="block-row__list-marker" aria-hidden="true">{marker}</span>}
          <div
            className="block-row__content-frame"
            style={textIndent ? { textIndent: `${textIndent}em` } : undefined}
          >
            <ReferenceAdornment placement="before" blockId={block.id} locate={(id) => { session.setActiveBlock(id); requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" })); }} />
            <Renderer
            block={block}
            session={session}
            selected={selected}
            contentRef={contentRef}
            empty={empty}
            align={align}
            lineHeight={lineHeight}
            placeholder={definition.placeholder?.(block) ?? contentPlaceholder(block.kind)}
            onInput={onInput}
            onKeyDown={onKeyDown}
            onFocus={onContentFocus}
            onSelectObject={onSelectObject}
            onTableSelection={onTableSelection}
            editorSelection={interactionSelection}
          />
          <ReferenceAdornment placement="after" blockId={block.id} locate={(id) => { session.setActiveBlock(id); requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: "center" })); }} />
          {block.data.type === "link" && <LinkBlockControls blockId={block.id} url={block.data.data.url} session={session} />}
          </div>
        </div>
        {block.children.map((childId) => store.getBlock(childId) ? (
          <BlockNode
            key={childId}
            blockId={childId}
            store={store}
            registry={registry}
            session={session}
            sessionKey={sessionKey}
            interaction={interaction}
            activeBlockId={activeBlockId}
            depth={depth + 1}
            markdownEnabled={markdownEnabled}
          />
        ) : null)}
      </div>
      {!session.state.editingLocked && definition.key !== "code" && (definition.key !== "content" || block.kind.type !== "paragraph" || listType || block.presentation.namedStyle) && (
        <button className="block-row__continue" type="button"
          aria-label="在此块下方继续正文" title="在此块下方继续正文"
          onMouseDown={event => event.preventDefault()}
          onClick={() => continueAfterBlock(session, block.id)}>
          <span aria-hidden="true">↵</span>
        </button>
      )}
      {contextMenu && <BlockContextMenu target={contextMenu} onDismiss={() => setContextMenu(null)} onCut={cutSelection} onCopy={() => void copySelection()} onPaste={(plainOnly) => void pasteSelection(plainOnly)} onClearFormat={clearFormat} onLink={insertLink} onSettings={openSettings} />}
    </section>
  );
}

/** Stable block subscription boundary; unrelated blocks do not re-render. */
export const BlockNode = memo(BlockNodeImpl, (previous, next) => (
  previous.blockId === next.blockId
  && previous.store === next.store
  && previous.registry === next.registry
  && previous.sessionKey === next.sessionKey
  && previous.interaction === next.interaction
  && previous.activeBlockId === next.activeBlockId
  && previous.session.editableBlocks === next.session.editableBlocks
  && previous.session.state.editingLocked === next.session.state.editingLocked
  && previous.depth === next.depth
  && previous.markdownEnabled === next.markdownEnabled
));
