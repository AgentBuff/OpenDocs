import { columnBands, parityBlank, sectionFlows } from "./runtime/sectionLayout.js";
import { TabInterval, DEFAULT_TAB_TWIPS } from "./blocks/paragraphTabs.js";
import { GridContext } from "./blocks/documentGrid.js";
import { dividerSegments, type DividerGap, observeContinuousWrap, observeEditablePages, pageColumns, pageGap } from "./runtime/editablePages.js";
import { DEFAULT_PAGE_SETUP } from "./chrome/PageSetupPanel.js";
import "./styles/editable-pages.css";
import { formatPreviewPageNumber, resolveBand } from "./runtime/sectionBands.js";
import { DocumentPrintContext, documentPrintPageRules } from "./runtime/documentOutput.js";
import { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { CSSProperties } from "react";
import { flushSync } from "react-dom";

import type { ArtifactPageSetup, HeaderFooterContent, DocumentNote, PageNumberFormat } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "./hooks/useBlockSession.js";
import { useBlockProjectionStructure } from "./store/blockProjectionStore.js";
import type { BlockProjectionStore } from "./store/blockProjectionStore.js";
import { createEditorBlockRegistry } from "./blocks/editorRegistry.js";
import { BlockNode } from "./blocks/BlockNode.js";
import type { BlockRegistry } from "./blocks/registry.js";
import { readDomTextSelection } from "./interaction/domSelection.js";
import { InteractionStore, useEditorSelection } from "./interaction/interactionStore.js";
import { OverlayCoordinator } from "./interaction/OverlayCoordinator.js";
import { continueAfterBlock } from "./blocks/behaviors/blockContinuation.js";
import { routeEditorPointerDown } from "./interaction/pointerRouter.js";
import { routeEditorKeyDown } from "./interaction/keyboardRouter.js";
import type { DocumentWatermark } from "@open-office/schema/artifact";
import { columnCount, columnGroups, customColumnStyle, watermarkBackground } from "./runtime/pageAppearance.js";

interface Props {
  session: BlockSessionApi;
  interaction?: InteractionStore;
  markdownEnabled?: boolean;
  layoutMode?: "page" | "wide";
  paginated?: boolean;
  zoom?: number;
  readOnlyGuard?: boolean;
}

/** Block Tree 的 DOM 视图。每个 block 都有稳定 id，行首操作区永远在正文左侧。 */
export function BlockEditor({
  session,
  interaction: sharedInteraction,
  markdownEnabled = true,
  layoutMode = "page",
  paginated = false,
  zoom = 100,
  readOnlyGuard = false,
}: Props) {
  const registryRef = useRef<BlockRegistry | null>(null);
  const interactionRef = useRef<InteractionStore | null>(null);
  if (!registryRef.current) registryRef.current = createEditorBlockRegistry();
  if (!interactionRef.current) interactionRef.current= new InteractionStore();
  const store = session.projection;
  const registry = registryRef.current;
  const interaction = sharedInteraction ?? interactionRef.current;
  const editorSelection = useEditorSelection(interaction);

  const structure = useBlockProjectionStructure(store);
  const { printProjection: readPrintProjection } = session;
  // Structural changes can reach the store before the session revision advances.
  // Render the new slots before binding visibility observers to the new roots.
  const printProjection = useMemo(() => {
    const projection = readPrintProjection();
    return projection && { ...projection, sections: sectionFlows(projection.sections, id => ["table","image"].includes(store.getBlock(id)?.kind.type ?? "")) };
  }, [readPrintProjection, structure.root, session.state.revision, session.snapshot]);
  // A section split can reparent existing slots even when root order is unchanged.
  const sectionLayout = printProjection?.sections.map(section => [section.sectionId, section.rootBlockIds.length, section.breakType, section.appearance?.columns, [...section.columnStarts], [...section.fullWidth]]);
  const appearance = printProjection?.sections[0]?.appearance;
  const layout = appearance?.columns ?? "single";
  const pageShading = appearance?.shading;
  const watermark = appearance?.watermark;
  const sectionKey = JSON.stringify([sectionLayout, layout]);
  const stageRef = useRef<HTMLDivElement>(null);
  const measuredHeightsRef = useRef(new Map<string, number>());
  const [visibleRootIds, setVisibleRootIds] = useState<ReadonlySet<string>>(
    () => new Set(structure.root.slice(0, INITIAL_MOUNTED_ROOTS)),
  );
  const [renderAllForPrint, setRenderAllForPrint] = useState(false);
  const activeRootId = useMemo(
    () => findContainingRoot(store, structure.root, session.state.activeBlockId),
    [session.state.activeBlockId, store, structure.root],
  );

  useLayoutEffect(() => {
    if (!session.state.loading && !session.state.editingLocked && stageRef.current) {
      session.restoreHistoryFocus(stageRef.current);
    }
  });

  // Native DOM selection is a renderer concern, but its semantic projection
  // is session-scoped. Restrict this bridge to ordinary text blocks: table
  // cells and object blocks have their own adapters and must not be flattened
  // into a fake paragraph selection.
  useEffect(() => {
    const syncDomSelection = () => {
      if (interaction.getSnapshot().kind === "document") return;
      const active = document.activeElement;
      if (!(active instanceof HTMLElement) || !active.matches(".block-row__content[contenteditable='true']")) return;
      const row = active.closest<HTMLElement>("[data-block-id]");
      const blockId = row?.dataset.blockId;
      if (!blockId) return;
      const selection = readDomTextSelection(active, blockId);
      if (selection) interaction.select(selection);
    };
    document.addEventListener("selectionchange", syncDomSelection);
    return () => document.removeEventListener("selectionchange", syncDomSelection);
  }, [interaction]);

  useEffect(() => {
    // The projection can publish roots while the session still renders its loading view.
    // Wait for the stage to mount; missing DOM does not mean virtualization is unavailable.
    if (session.state.loading) return;
    const stage = stageRef.current;
    const scrollRoot = stage?.closest<HTMLElement>(".editor__surface--blocks") ?? null;
    if (!stage || !scrollRoot) return;
    if (typeof IntersectionObserver === "undefined") {
      setVisibleRootIds(new Set(structure.root));
      return;
    }
    const intersectionObserver = new IntersectionObserver((entries) => {
      setVisibleRootIds((current) => {
        const next = new Set(current);
        let changed = false;
        for (const entry of entries) {
          const id = (entry.target as HTMLElement).dataset.virtualBlockId;
          if (!id) continue;
          if (entry.isIntersecting && !next.has(id)) {
            next.add(id);
            changed = true;
          } else if (!entry.isIntersecting && next.delete(id)) {
            changed = true;
          }
        }
        return changed ? next : current;
      });
    }, { root: scrollRoot, rootMargin: "1000px 0px", threshold: 0 });
    const resizeObserver = typeof ResizeObserver === "undefined" ? null : new ResizeObserver((entries) => {
      for (const entry of entries) {
        const element = entry.target as HTMLElement;
        const id = element.dataset.virtualBlockId;
        if (id && (entry.contentRect.height > 0 || element.querySelector("[data-floating-layer]"))) measuredHeightsRef.current.set(id, entry.contentRect.height);
      }
    });
    const slots = stage.querySelectorAll<HTMLElement>("[data-virtual-block-id]");
    slots.forEach((slot) => {
      intersectionObserver.observe(slot);
      resizeObserver?.observe(slot);
    });
    return () => {
      intersectionObserver.disconnect();
      resizeObserver?.disconnect();
    };
  }, [session.state.loading, structure.root, sectionKey]);

  useEffect(() => {
    const beforePrint = () => flushSync(() => setRenderAllForPrint(true));
    const afterPrint = () => setRenderAllForPrint(false);
    window.addEventListener("beforeprint", beforePrint);
    window.addEventListener("afterprint", afterPrint);
    return () => {
      window.removeEventListener("beforeprint", beforePrint);
      window.removeEventListener("afterprint", afterPrint);
    };
  }, []);

  useLayoutEffect(() => {
    if (!stageRef.current || (paginated && !renderAllForPrint)) return;
    return observeContinuousWrap(stageRef.current, store, zoom);
  }, [paginated, renderAllForPrint, printProjection, structure.root, visibleRootIds, zoom, store, sectionKey]);

  const [sheetEdges, setSheetEdges] = useState<number[][]>([]);
  const [dividerGaps, setDividerGaps] = useState<DividerGap[][]>([]);
  const livePages = paginated && !renderAllForPrint;
  const payload = session.snapshot?.artifact.payload;
  const tabInterval = payload?.kind === "document" ? payload.data.pageSemantics.defaultTabStopTwips : undefined;
  const sections = printProjection?.sections ?? [{ sectionId: null, appearance: undefined, breakType: undefined, columnStarts: new Set<string>(), fullWidth: new Set<string>(), rootBlockIds: structure.root, pageSetup: structure.pageSetup, header: null, footer: null, pageNumbering: null }];
  useLayoutEffect(() => {
    if (!paginated || !stageRef.current || renderAllForPrint || session.state.loading) return;
    return observeEditablePages(stageRef.current, sections, "single", store, zoom, (edges,gaps) => {
      setSheetEdges(edges);
      setDividerGaps(gaps);
    });
  }, [paginated, renderAllForPrint, session.state.loading, printProjection, structure.root, layout, store, zoom]);

  if (session.state.loading) return <div className="block-editor__loading">正在加载文档…</div>;
  if (structure.root.length === 0) return <div className="block-editor__loading">{session.state.error ?? "文档不可用"}</div>;

  // Sheet decorations are separate from editable slots so reflow preserves selection.
  const sheetCount = sheetEdges.reduce((sum, edges) => sum + edges.length, 0);
  let sheetIndex = 0;
  let number = 1;
  let format: PageNumberFormat = "decimal";
  const decorations = livePages && sections.map((section, index) => {
    const setup = section.pageSetup ?? DEFAULT_PAGE_SETUP;
    const first = parityBlank(section.breakType, sheetIndex + 1) ? 1 : 0;
    const edges = sheetEdges[index] ?? [];
    const columnLayout = section.appearance?.columns;
    const dividers = typeof columnLayout === "object" && columnLayout.custom.separator
      ? pageColumns((setup.width-setup.marginLeft-setup.marginRight)*4/3, columnLayout) : [];
    return (
      <div className="editable-pages" aria-hidden="true" style={{ "--sheet-gap": pageGap + "px" } as CSSProperties}>
        {edges.map((end, i) => {
          const top = i ? edges[i - 1]! + pageGap : 0;
          if (i === first && section.pageNumbering) {
            number = section.pageNumbering.startAt;
            format = section.pageNumbering.format;
          }
          const current = number++;
          const label = formatPreviewPageNumber(current, format);
          return (
            <div key={i} data-label={++sheetIndex} style={{ top, height: end - top }}>
              {i >= first && dividers.slice(1).map(({left},n) =>
                dividerSegments(dividerGaps[index] ?? [], i, end-top-(setup.marginTop+setup.marginBottom)*4/3)
                  .map((part,m) => <span key={n+"-"+m} className="editable-pages__column-line" style={{
                    position:"absolute", top:setup.marginTop*4/3 + part.top, height:part.height,
                    left:setup.marginLeft*4/3 + (left + dividers[n].left + dividers[n].width)/2,
                    borderLeft:"1px solid var(--oo-color-border,#ccc)",
                  }}/>))}
              {(["header", "footer"] as const).map(kind => {
                const band = section[kind];
                if (!band || i < first) return null;
                const height = kind === "header" ? setup.marginTop : setup.marginBottom;
                return <PageBand key={kind} kind={kind} content={resolveBand(section, band, i === first, current)}
                  pageNumber={label} total={sheetCount} style={{ left: setup.marginLeft + "pt", right: setup.marginRight + "pt", height: height + "pt" }} />;
              })}
            </div>
          );
        })}
      </div>
    );
  });

  const renderSlot = (id: string) => {
    // A narrow review panel can temporarily reduce the scroll root to zero
    // width. Keep short documents mounted through that transition.
    const mounted = renderAllForPrint || structure.root.length <= INITIAL_MOUNTED_ROOTS ||
      visibleRootIds.has(id) || activeRootId === id;
    return (
      <div
        key={id}
        className="block-editor__virtual-slot"
        data-virtual-block-id={id}
        data-virtual-mounted={mounted ? "true" : "false"}
        aria-hidden={mounted ? undefined : true}
        style={!mounted ? { height: measuredHeightsRef.current.get(id) ?? DEFAULT_ROOT_HEIGHT } : undefined}
      >
        {mounted && (
          <BlockNode
            blockId={id}
            store={store}
            registry={registry}
            session={session}
            sessionKey={session.snapshot?.artifact.artifactId ?? ""}
            interaction={interaction}
            activeBlockId={session.state.activeBlockId}
            depth={0}
            markdownEnabled={markdownEnabled}
          />
        )}
      </div>
    );
  };

  return (
    <OverlayCoordinator interaction={interaction}>
    <DocumentPrintContext.Provider value={renderAllForPrint}>
    <div
      ref={stageRef}
      className={`block-editor__stage${layoutMode === "wide" ? " block-editor__stage--wide" : ""}`}
      data-document-selected={editorSelection.kind === "document" || undefined}
      data-layout-mode={paginated ? "paged" : layoutMode}
      style={zoom !== 100 ? { zoom: zoom / 100 } : undefined}
      role="document"
      aria-label="文档正文"
    >
      <style media="print">{documentPrintPageRules(sections)}</style>
      {sections.map((section, index) => {
        const layout = section.appearance?.columns ?? "single";
        const sheetColumns = columnCount(layout);
        const unequal = typeof layout === "object" || layout === "left" || layout === "right";
        const layoutName = typeof layout === "object" ? "custom" : layout;
        return (<article
          key={section.sectionId ?? "default-section"}
          className={`block-editor__page${readOnlyGuard ? " is-readonly-guard" : ""}`}
          data-section-id={section.sectionId ?? undefined}
          data-column-layout={layoutName}
          data-columns={sheetColumns > 1 ? sheetColumns : undefined}
          data-readonly-guard={readOnlyGuard ? "true" : undefined}
          aria-label={section.sectionId ? `文档节 ${section.sectionId}` : "文档编辑区"}
          style={{
            ...pageStyle(section.pageSetup ?? (paginated ? DEFAULT_PAGE_SETUP : null)),
            ...(section.pageSetup ? { page: `ooSection${index}` } : {}),
            ...(pageShading && pageShading.toUpperCase() !== "#FFFFFF" ? { backgroundColor: pageShading } : {}),
            ...(pageShading?.toUpperCase() === "#1E2430" ? { color: "#E5E7EB" } : {}),
          }}
          onContextMenu={(event) => event.preventDefault()}
          onPointerDownCapture={(event) => routeEditorPointerDown(event, interaction)}
          onClick={event => {
            if (readOnlyGuard || session.state.editingLocked || renderAllForPrint || event.defaultPrevented ||
              event.button !== 0 || event.detail > 1 || event.shiftKey || event.ctrlKey || event.metaKey || event.altKey) return;
            const page = event.currentTarget;
            const target = event.target;
            if (!(target instanceof HTMLElement) || !page.contains(target)) return;
            // The bottom margin of a code editor belongs to its row. Avoid
            // intercepting clicks on the textarea, resize handle or toolbar.
            if (target.matches(".block-row__body, .block-row__content-shell, .block-row__content-frame, .block-row")) {
              const row = target.closest<HTMLElement>(".block-row");
              if (!row?.classList.contains("block-row--code")) return;
              const code = row.querySelector<HTMLElement>(".code-block");
              if (row.dataset.blockId && code && event.clientY >= code.getBoundingClientRect().bottom)
                continueAfterBlock(session, row.dataset.blockId);
              return;
            }
            if (target !== page && !target.matches(".block-editor__page-body, .page-column-grid > div")) return;
            const last = section.rootBlockIds.at(-1);
            if (!last) return;
            const slot = page.querySelector<HTMLElement>('[data-virtual-block-id="' + CSS.escape(last) + '"]');
            if (!slot || event.clientY < slot.getBoundingClientRect().bottom) return;
            continueAfterBlock(session, last, "paper");
          }}
          onKeyDownCapture={(event) => {
            if (event.target instanceof Element && event.target.closest("[data-edit-grant]")) return;
            if (session.canFillPrompts && event.target instanceof HTMLInputElement &&
              event.target.matches(".block-doc-control__input--text:enabled")) return;
            if (readOnlyGuard && !event.metaKey && !event.ctrlKey && !["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight", "PageUp", "PageDown", "Home", "End", "Escape", "Tab"].includes(event.key)) {
              event.preventDefault();
              return;
            }
            routeEditorKeyDown(event, { interaction, registry, session });
          }}
        >
          {decorations && decorations[index]}
          {watermark && (
            <PageWatermarkOverlay config={watermark} />
          )}
          {!livePages && section.header && <PageBand kind="header" content={resolveBand(section, section.header, true, section.pageNumbering?.startAt ?? 1)}
            pageNumber={section.pageNumbering ? formatPreviewPageNumber(section.pageNumbering.startAt, section.pageNumbering.format) : index ? "页码" : "1"} />}
          <TabInterval.Provider value={tabInterval ?? DEFAULT_TAB_TWIPS}>
          <GridContext.Provider value={section.pageSetup?.grid}>
          {section.fullWidth.size && !livePages ? (
            <div className="block-editor__page-body">
              {columnBands(section.rootBlockIds, section.fullWidth).map(ids =>
                section.fullWidth.has(ids[0]!) ? renderSlot(ids[0]!) :
                <div key={"band-"+ids[0]} className="page-column-grid" data-column-layout={layoutName} style={customColumnStyle(layout)}>
                  {columnGroups(ids, layout).map((group, i) => <div key={i}>{group.map(renderSlot)}</div>)}
                </div>)}
            </div>
          ) : unequal ? (
            <div className="block-editor__page-body page-column-grid" data-column-layout={layoutName} style={customColumnStyle(layout)}>
              {columnGroups(section.rootBlockIds, layout).map((ids, i) => <div key={i}>{ids.map(renderSlot)}</div>)}
            </div>
          ) : (
            <div className={`block-editor__page-body${sheetColumns > 1 ? ` block-editor__page-body--cols-${sheetColumns}` : ""}`}>
              {section.rootBlockIds.map(renderSlot)}
            </div>
          )}
          </GridContext.Provider>
          </TabInterval.Provider>
          {!livePages && section.footer && <PageBand kind="footer" content={resolveBand(section, section.footer, true, section.pageNumbering?.startAt ?? 1)}
            pageNumber={section.pageNumbering ? formatPreviewPageNumber(section.pageNumbering.startAt, section.pageNumbering.format) : index ? "页码" : "1"} />}
        </article>);
      })}
      {printProjection && (
        <DocumentNotes
          title="脚注"
          notes={printProjection.footnotes}
          pageWidth={layoutMode !== "wide" && sections[0]?.pageSetup ? `${sections[0].pageSetup.width * 96 / 72}px` : undefined}
          onLocate={(blockId) => {
            session.setActiveBlock(blockId);
            requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(blockId)}"]`)?.scrollIntoView({ block: "center", behavior: "smooth" }));
          }}
        />
      )}
      {printProjection && (
        <DocumentNotes
          title="尾注"
          notes={printProjection.endnotes}
          pageWidth={layoutMode !== "wide" && sections[0]?.pageSetup ? `${sections[0].pageSetup.width * 96 / 72}px` : undefined}
          onLocate={(blockId) => {
            session.setActiveBlock(blockId);
            requestAnimationFrame(() => document.querySelector(`[data-block-id="${CSS.escape(blockId)}"]`)?.scrollIntoView({ block: "center", behavior: "smooth" }));
          }}
        />
      )}
    </div>
    </DocumentPrintContext.Provider>
    </OverlayCoordinator>
  );
}

const INITIAL_MOUNTED_ROOTS = 16;
const DEFAULT_ROOT_HEIGHT = 32;

/** Keep the active root subtree mounted even when its slot leaves the viewport. */
function findContainingRoot(
  store: BlockProjectionStore,
  roots: readonly string[],
  activeBlockId: string | null,
): string | null {
  if (!activeBlockId) return null;
  const contains = (id: string): boolean => {
    if (id === activeBlockId) return true;
    return store.getBlock(id)?.children.some(contains) ?? false;
  };
  return roots.find(contains) ?? null;
}

function PageBand({ kind, content, pageNumber, total, style }: { kind: "header" | "footer"; content: HeaderFooterContent; pageNumber: string; total?: number; style?: CSSProperties }) {
  return (
    <div style={style} className={`block-editor__${kind}`} aria-label={kind === "header" ? "页眉" : "页脚"}>
      {content.segments.map((segment, index) => {
        if (segment.type === "text") return <span key={index}>{segment.content.text}</span>;
        if (segment.type === "pageNumber") return <span key={index} aria-label="页码">{pageNumber}</span>;
        return <span key={index} aria-label="总页数" title={total ? undefined : "分页预览时计算"}>{total ?? "总页数"}</span>;
      })}
    </div>
  );
}

function DocumentNotes({
  title,
  notes,
  pageWidth,
  onLocate,
}: {
  title: string;
  notes: DocumentNote[];
  pageWidth?: string;
  onLocate?: (blockId: string) => void;
}) {
  if (notes.length === 0) return null;
  return (
    <aside className="block-editor__notes" aria-label={title} style={pageWidth ? { width: pageWidth } : undefined}>
      <div className="block-editor__notes-head">
        <strong>{title}</strong>
        <span>{notes.length} 条</span>
      </div>
      <ol>
        {notes.map((note) => (
          <li key={note.id}>
            <button
              type="button"
              className="block-editor__notes-link"
              title="点击定位到正文引用位置"
              onClick={() => onLocate?.(note.anchor.blockId)}
            >
              {note.content.map((content) => content.text).join("\n")}
            </button>
          </li>
        ))}
      </ol>
    </aside>
  );
}

function PageWatermarkOverlay({ config }: { config: DocumentWatermark }) {
  const dataUri = watermarkBackground(config);
  return (
    <div
      className="block-editor__watermark"
      aria-hidden="true"
      data-watermark-text={config.text}
      style={{ backgroundImage: dataUri }}
    />
  );
}

function pageStyle(pageSetup: ArtifactPageSetup | null): CSSProperties | undefined {
  if (!pageSetup) return undefined;
  const toPx = (points: number) => `${points * 96 / 72}px`;
  return {
    width: toPx(pageSetup.width),
    minHeight: toPx(pageSetup.height),
    paddingTop: toPx(pageSetup.marginTop),
    paddingRight: toPx(pageSetup.marginRight),
    paddingBottom: toPx(pageSetup.marginBottom),
    paddingLeft: toPx(pageSetup.marginLeft),
  };
}
