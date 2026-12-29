import { prepareProjectedTabs } from "../blocks/paragraphTabs.js";
import { gridStyle } from "../blocks/documentGrid.js";
import {alignTextRuns,paragraphGapCss,spaceMixedText,mixedSpacing,contextualGaps,OMIT_BEFORE,OMIT_AFTER,lineHeightCss,paragraphLayout} from "../blocks/paragraphLayout.js";
import { zIndex } from "../blocks/shapes/floating.js";
import { connections } from "../blocks/shapes/connections.js";
import { shapeSettings, shapeSvg } from "../blocks/shapes/shapeView.js";
import { videoType } from "../blocks/videoAttachment.js";
import { headingCss, isQuickStyle, namedStyleCss } from "../toolbar/documentStyles.js";
import { effectiveOutlineLevel, readTocSettings, tocData } from "../runtime/tocSettings.js";
import type { DocumentPrintProjection } from "@open-office/schema/api";
import { CURRENT_SCHEMA_VERSION, type DocumentBlock, type DocumentModel, type ImageBlock, type RichText } from "@open-office/schema/artifact";
import type { BlockTextSelection } from "../utils/blockSelection.js";
import { listLabel, listOrdinals, markerStyle } from "../blocks/listMarkers.js";
import { richTextToClipboardDom, richTextToDom } from "../blocks/richText.js";
import { formatSize } from "../utils/formatSize.js";
import { cellPlainText, projectCellImages } from "../blocks/table/cellImages.js";
import { mergedCellProjection } from "../blocks/table/model.js";
import { resolveDocumentReference } from "./documentReferences.js";

/** Explicit document selection projects the whole canonical tree, including unmounted blocks. */
export function documentTextRanges(model: DocumentModel): BlockTextSelection[] {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const ranges: BlockTextSelection[] = [];
  for (const { block } of walkBlocks(byId, model.root)) {
    if (block.content && block.kind.type !== "code") {
      ranges.push({ blockId: block.id, start: 0, end: Array.from(block.content.text).length });
    }
  }
  return ranges;
}

function* walkBlocks(byId: Map<string, DocumentBlock>, roots: readonly string[]) {
  const pending = roots.map(id => ({ id, depth: 0 })).reverse();
  while (pending.length) {
    const { id, depth } = pending.pop()!;
    const block = byId.get(id);
    if (!block) continue;
    yield { block, depth };
    for (let i = block.children.length - 1; i >= 0; i--) pending.push({ id: block.children[i], depth: depth + 1 });
  }
}

function indexProjection(model: DocumentModel) {
  const byId = new Map(model.blocks.map(block => [block.id, block]));
  const ordinals = listOrdinals(model.root, byId);
  const sections = new Map(model.pageSemantics.sections.map(section => [section.startBlockId, section]));
  const sectionIds = new Map<string,number>();
  let sectionIndex = 0;
  const grids = new Map<string, NonNullable<typeof model.pageSetup>["grid"]>();
  let grid = model.pageSetup?.grid;
  for (const id of model.root) {
    const section = sections.get(id);
    if (section) sectionIndex++;
    if (byId.get(id)?.data.type === "extension") sectionIds.set(id,sectionIndex);
    if (section) grid = (section.pageSetup ?? model.pageSetup)?.grid;
    if (grid) grids.set(id, grid);
  }
  return { byId, ordinals, grids, sectionIds, gaps: contextualGaps(model.root,byId) };
}

type GeneratedReferences = DocumentPrintProjection["generatedReferences"];
type ProjectedReference = Pick<GeneratedReferences[number], "placement" | "text">;
interface PrintIndex {
  tree: ReturnType<typeof indexProjection>;
  source: GeneratedReferences;
  references: Map<string, ProjectedReference>;
}

// The WASM adapter returns immutable values. All sections use the same resolved references,
// including caption numbering and broken targets that depend on blocks outside this section.
const printIndexes = new WeakMap<DocumentModel, PrintIndex>();

export function projectPrintSection(
  model: DocumentModel, rootBlockIds: readonly string[], assetUrl: (id: string) => string,
  includeNotes: boolean, generatedReferences: GeneratedReferences,
): HTMLElement {
  let index = printIndexes.get(model);
  if (!index || index.source !== generatedReferences) {
    index = {
      tree: index?.tree ?? indexProjection(model),
      source: generatedReferences,
      references: new Map(generatedReferences.map(item => [item.blockId, item])),
    };
    printIndexes.set(model, index);
  }
  return projectContent(model, assetUrl, {
    mode: "preview", index: index.tree, roots: rootBlockIds, references: index.references, includeNotes,
  }).container;
}

export interface DocumentClipboardPayload { text: string; html: string }

export function documentClipboardPayload(model: DocumentModel, assetUrl: (id: string) => string, referenceSource: DocumentModel = model): DocumentClipboardPayload {
  const { container, text } = projectDocumentContent(model, assetUrl, referenceSource, true);
  return { text, html: container.innerHTML };
}

export type ProjectedTextRenderer = (
  content: RichText, target: { blockId: string; rowId?: string; cellId?: string }, paragraph?: HTMLElement,
) => DocumentFragment;

export function projectDocumentContent(model: DocumentModel, assetUrl: (id: string) => string,
  referenceSource: DocumentModel = model, clipboard = false, renderText?: ProjectedTextRenderer, readerAnchors = false) {
  const references = new Map<string, ProjectedReference>();
  for (const caption of model.references.captions) {
    references.set(caption.blockId, { placement: "before", text: resolveDocumentReference(referenceSource, caption.id, "labelAndNumber")?.text ?? "题注目标已删除" });
  }
  for (const reference of model.references.crossReferences) {
    references.set(reference.blockId, { placement: "after", text: resolveDocumentReference(referenceSource, reference.targetId, reference.display)?.text ?? "引用目标已删除" });
  }
  return projectContent(model, assetUrl, {
    mode: clipboard ? "clipboard" : "reader", index: indexProjection(model), roots: model.root, references, includeNotes: true, renderText, readerAnchors,
  });
}

interface ProjectionOptions {
  mode: "preview" | "clipboard" | "reader";
  index: ReturnType<typeof indexProjection>;
  roots: readonly string[];
  references: ReadonlyMap<string, ProjectedReference>;
  includeNotes: boolean;
  renderText?: ProjectedTextRenderer;
  readerAnchors?: boolean;
}

function projectContent(model: DocumentModel, assetUrl: (id: string) => string, options: ProjectionOptions) {
  const { mode, index, roots, references, includeNotes } = options;
  const renderText: ProjectedTextRenderer = options.renderText ?? ((text, target) => {
    const content = mode === "clipboard" ? richTextToClipboardDom(text) : richTextToDom(text);
    if (!options.readerAnchors || mode !== "reader") return content;
    const wrapper = document.createElement("span");
    wrapper.dataset.reviewBlock = target.blockId;
    if (target.rowId && target.cellId) {
      wrapper.dataset.reviewRow = target.rowId;
      wrapper.dataset.reviewCell = target.cellId;
    }
    wrapper.append(content);
    const fragment = document.createDocumentFragment();
    fragment.append(wrapper);
    return fragment;
  });
  const preview = mode === "preview";
  const clipboard = mode === "clipboard";
  const root = document.createElement("div");
  if (preview) root.style.whiteSpace = "pre-wrap";
  const plain: string[] = [];
  const outline: import("@open-office/document-engine").DocumentTocItem[] = [];
  const targets = new Map<string, string[]>();
  if (!clipboard && !preview && !options.renderText) {
    for (const entry of [...model.references.bookmarks, ...model.references.captions]) {
      const ids = targets.get(entry.blockId) ?? [];
      ids.push(entry.id);
      targets.set(entry.blockId, ids);
    }
  }
  const parents: HTMLElement[] = [root];
  let grid = model.pageSetup?.grid;
  for (const { block, depth } of walkBlocks(index.byId, roots)) {
    const container = parents[depth];
    parents[depth + 1] = container;
    const isGroup = ["page", "columns", "column"].includes(block.kind.type);
    const node = document.createElement(block.kind.type === "heading" ? `h${Math.min(Number(block.kind.level), 6)}`
      : block.kind.type === "quote" ? "blockquote" : block.kind.type === "code" ? "pre"
      : preview && block.data.type === "image" ? "figure" : preview && isGroup ? "div" : "p");
    // Clipboard headings carry their semantic level, not direct run formatting.
    if (!clipboard && block.kind.type === "heading") {
      Object.assign(node.style, headingCss(Number(block.kind.level)));
    }
    if (block.kind.type === "heading" && Number(block.kind.level) > 6) {
      node.setAttribute("role", "heading");
      node.setAttribute("aria-level", String(block.kind.level));
    }
    if (block.kind.type === "paragraph") {
      const name = block.presentation.namedStyle?.name;
      Object.assign(node.style, namedStyleCss(name));
      if (clipboard && isQuickStyle(name)) node.dataset.agentbuffStyle = name;
    }
    const gaps=index.gaps.get(block.id)??0;
    const height=block.presentation.lineHeight;
    if (!depth) grid = index.grids.get(block.id);
    if(!clipboard || typeof height!=="number" || height!==1)node.style.lineHeight=String(lineHeightCss(height));
    if (!clipboard && grid && block.content) {
      const style = gridStyle(grid, height, block.presentation.snapToGrid);
      if (style["--doc-grid-spacing"]) {
        node.style.setProperty("--doc-grid-spacing", style["--doc-grid-spacing"]);
        node.dataset.characterGrid = "true";
        node.style.letterSpacing = "var(--doc-grid-spacing)";
      }
      if (style.lineHeight) node.style.lineHeight = String(style.lineHeight);
    }
    if(clipboard && typeof height!=="number")node.dataset.agentbuffLineHeight=JSON.stringify(height);
    const depthInOutline = effectiveOutlineLevel(block);
    if (clipboard && block.presentation.outlineLevel !== undefined) {
      node.dataset.agentbuffOutline = String(block.presentation.outlineLevel);
    }
    if (depthInOutline && block.content) {
      if (mode === "reader") outline.push({ blockId: block.id, level: depthInOutline, text: block.content.text });
      if (!preview) node.id = `toc-heading-${block.id}`;
      if (!clipboard) {
        node.dataset.outlineLevel = String(depthInOutline);
        node.setAttribute("role", "heading");
        node.setAttribute("aria-level", String(depthInOutline));
      }
    } else if (!clipboard && block.kind.type === "heading") {
      node.setAttribute("role", "presentation");
      node.removeAttribute("aria-level");
    }
    if (preview) {
      setPrintBlockLayout(node, block, depth, gaps);
      if (isGroup) parents[depth + 1] = node;
    }
    const {indentStart, indentEnd, spacingBefore, spacingAfter, wordBreak, firstLineIndent, hangingIndent} = block.presentation;
    const copyLayout = clipboard && block.content && (indentStart || indentEnd || spacingBefore || spacingAfter || wordBreak || firstLineIndent || hangingIndent || block.presentation.tabStops?.length || block.presentation.snapToGrid !== undefined || block.presentation.align !== "left");
    if (!clipboard || copyLayout) {
      for (const id of targets.get(block.id) ?? []) {
        const target = document.createElement("span");
        target.id = `reference-${id}`;
        container.append(target);
      }
      const { align, list, pageBreakBefore, keepLines } = block.presentation;
      node.style.textAlign = align;
      if (block.presentation.wordBreak) {
        node.style.wordBreak = "break-all";
        node.style.lineBreak = "anywhere";
        if (align === "justify") node.style.textAlignLast = "justify";
      }
      Object.assign(node.style,paragraphLayout(block.presentation));
      if(!preview){
        if (indentStart) node.style.marginInlineStart = indentStart * 24 + "px";
        if (indentEnd) node.style.marginInlineEnd = indentEnd * 24 + "px";
        if (spacingBefore && !(gaps & OMIT_BEFORE)) node.style.paddingTop = paragraphGapCss(spacingBefore);
        if (spacingAfter && !(gaps & OMIT_AFTER)) node.style.paddingBottom = paragraphGapCss(spacingAfter);
        if (copyLayout) {
          node.dataset.agentbuffParagraph = JSON.stringify({indentStart,indentEnd,spacingBefore,spacingAfter,wordBreak,firstLineIndent,hangingIndent,tabStops:block.presentation.tabStops,snapToGrid:block.presentation.snapToGrid});
        }
      }
      if(block.presentation.keepNext) node.dataset.keepNext="true";
      if(block.presentation.widowControl) node.dataset.widowControl="true";
      node.style.textIndent = `${firstLineIndent - hangingIndent}em`;
      if (pageBreakBefore) node.style.breakBefore = "page";
      if (keepLines) node.style.breakInside = "avoid";
      if (list && !preview && !block.presentation.indentStart) node.style.marginInlineStart = String(list.level + 1) + "em";
      if (!clipboard && block.data.type === "todo") node.append(document.createTextNode(block.data.data.checked ? "☑ " : "☐ "));
    }
    if (block.data.type === "table") {
      const table = document.createElement("table");
      if (preview) {
        setPrintBlockLayout(table, block, depth);
        const columns = document.createElement("colgroup");
        for (const column of block.data.data.columns) {
          const col = document.createElement("col");
          if (column.width !== null) col.style.width = `${column.width}px`;
          columns.append(col);
        }
        table.append(columns);
      }
      // The HTML view cannot express covered cells. Keep their validated import data alongside it.
      if (clipboard) table.dataset.openOfficeTable = JSON.stringify({ schemaVersion: CURRENT_SCHEMA_VERSION, data: block.data.data });
      for (const row of block.data.data.rows) {
        const tr = table.insertRow();
        if (preview && row.height !== null) tr.style.height = `${row.height}px`;
        for (const [index, cell] of row.cells.entries()) {
          const span = mergedCellProjection(block.data.data, row.id, block.data.data.columns[index]?.id ?? "");
          if (span === null) continue;
          const td = tr.insertCell();
          if (span) { td.rowSpan = span.rowSpan; td.colSpan = span.colSpan; }
          if (!clipboard && cell.style) {
            td.style.textAlign = cell.style.horizontalAlign ?? "";
            td.style.verticalAlign = cell.style.verticalAlign ?? "";
            td.style.backgroundColor = cell.style.fillColor ?? "";
            for (const edge of ["top", "right", "bottom", "left"] as const) {
              const border = cell.style.borders?.[edge];
              if (border) td.style.setProperty(`border-${edge}`, `${border.width}px ${border.style} ${border.color}`);
            }
          }
          td.append(projectCellImages(renderText(cell.content, { blockId: block.id, rowId: row.id, cellId: cell.id }), cell.images, assetUrl));
        }
      }
      if (preview) addObjectReference(table, references.get(block.id));
      container.append(table);
      plain.push(block.data.data.rows.map((row) => row.cells.map(cellPlainText).join("\t")).join("\n"));
      continue;
    }
    if (block.data.type === "attachment") {
      const { assetId, fileName, size } = block.data.data;
      if (clipboard) {
        node.append(document.createTextNode(fileName));
      } else if (preview) {
        node.classList.add("block-attachment");
        const name = document.createElement("span");
        name.className = "block-attachment__name";
        name.textContent = fileName;
        const bytes = document.createElement("span");
        bytes.className = "block-attachment__size";
        bytes.textContent = formatSize(size);
        node.append(name, bytes);
      } else {
        const link = document.createElement("a");
        link.href = assetUrl(assetId);
        link.download = fileName;
        link.textContent = fileName;
        link.setAttribute("aria-label", `下载 ${fileName}`);
        if (videoType(fileName)) {
          const video = document.createElement("video");
          video.controls = video.playsInline = true;
          video.preload = "metadata";
          video.src = link.href;
          video.setAttribute("aria-label", "播放 " + fileName);
          video.setAttribute("controlslist", "nodownload");
          video.className = "document-reader__video";
          video.onerror = () => video.replaceWith(document.createTextNode("视频无法播放。"));
          node.append(video);
        }
        node.append(link);
      }
      plain.push(fileName);
    } else if (block.data.type === "image") {
      const image = document.createElement("img");
      image.src = assetUrl(block.data.data.assetId);
      image.alt = block.data.data.alt;
      if (preview) appendPrintImage(node, image, block.data.data);
      else {
        const {size, placement} = block.data.data;
        if (size.width !== null) image.style.width = size.width + "px";
        if (size.height !== null) image.style.height = size.height + "px";
        if (placement.wrapSide) image.style.cssFloat = placement.wrapSide;
        if (placement.offsetX) image.style.marginLeft = placement.offsetX + "px";
        if (placement.offsetY) image.style.marginTop = placement.offsetY + "px";
        node.append(image);
      }
      plain.push(`[图片${image.alt ? `：${image.alt}` : ""}]`);
    } else if (block.content) {
      const reference = references.get(block.id);
      const before = reference?.placement === "before" ? `${reference.text} ` : "";
      const after = reference?.placement === "after" ? ` ${reference.text}` : "";
      const list = block.presentation.list;
      const prefix = list ? listLabel(list, index.ordinals.get(block.id)) + " " : "";
      const def=list?.levels?.[list.level];
      if(def){
        node.style.marginInlineStart = `min(65%, ${def.indent/15}px)`;
        const marker=document.createElement("span");
        Object.assign(marker.style,markerStyle(def),{display:"inline-block",boxSizing:"border-box",textAlign:def.align});
        marker.textContent=prefix.trimEnd();
        node.append(marker);
      }else if (prefix) node.append(document.createTextNode(prefix));
      const text = `${prefix}${before}${block.content.text}${after}`;
      if (before) node.append(document.createTextNode(before));
      const fragment = renderText(block.content, {blockId:block.id}, node);
      if (block.presentation.textAlignment) {
        node.dataset.agentbuffTextAlignment = block.presentation.textAlignment;
        alignTextRuns(fragment, block.presentation.textAlignment);
      }
      if(!clipboard)spaceMixedText(fragment,mixedSpacing(block.presentation));
      node.append(fragment);
      if (!clipboard && block.content.text.includes("\t")) {
        prepareProjectedTabs(node,block.presentation.tabStops,model.pageSemantics.defaultTabStopTwips);
      }
      if (preview && !node.hasChildNodes()) node.append(document.createElement("br"));
      if (after) node.append(document.createTextNode(after));
      if (block.data.type === "link") {
        const url = block.data.data.url;
        if (/^(https?:|mailto:|tel:)/i.test(url)) {
          const anchor = document.createElement("a");
          anchor.href = url;
          if (options.readerAnchors && url.includes("diagram=")) anchor.dataset.diagramLink = "true";
          anchor.append(...node.childNodes);
          node.append(anchor);
        }
        plain.push(`${text} (${url})`);
      } else plain.push(block.data.type === "todo" ? `${block.data.data.checked ? "[x]" : "[ ]"} ${text}` : text);
    } else if (block.kind.type === "divider") {
      node.append(document.createElement("hr"));
      plain.push("---");
    } else if (tocData(block)) {
      const settings = readTocSettings(tocData(block)?.raw);
      if (settings.font) node.style.fontFamily = settings.font;
      node.textContent = settings.title;
      node.style.fontWeight = "bold";
      plain.push(settings.title);
      if (preview) addObjectReference(node, references.get(block.id));
      container.append(node);
      // Project each entry separately so the title's break-before is applied
      // just once and long lists can continue on the next page or column.
      for (const { block: target } of walkBlocks(index.byId, model.root)) {
        const level = effectiveOutlineLevel(target);
        if (!target.content || !level || level > settings.maxLevel) continue;
        const entry = document.createElement("p");
        entry.dataset.keepLines = "true";
        if (settings.font) entry.style.fontFamily = settings.font;
        entry.style.margin = "0.28em 0";
        entry.style.paddingInlineStart = settings.indent ? `${(level - 1) * 1.1}em` : "0";
        const link = document.createElement("a");
        link.href = `#toc-heading-${encodeURIComponent(target.id)}`;
        link.dataset.tocTarget = target.id;
        Object.assign(link.style, { display: "flex", alignItems: "baseline", textDecoration: "none", color: "inherit" });
        const label = document.createElement("span");
        label.style.overflowWrap = "anywhere";
        label.textContent = target.content?.text.trim() || "未命名标题";
        plain.push(label.textContent);
        link.append(label);
        if (preview && settings.showPageNumbers) {
          const dots = document.createElement("span");
          Object.assign(dots.style, { flex: "1", borderBottom: `1px ${settings.leader ?? "dotted"} currentColor`, margin: "0 0.4em" });
          const number = document.createElement("span");
          number.dataset.tocNumber = "";
          Object.assign(number.style, { width: "4em", flexShrink: "0", textAlign: "right", whiteSpace: "nowrap" });
          number.textContent = "–";
          link.append(dots, number);
        }
        entry.append(link);
        container.append(entry);
      }
      continue;
    } else if (block.data.type === "extension" && !clipboard) {
      const ext = block.data.data;
      const raw = ext.raw && typeof ext.raw === "object" ? (ext.raw as Record<string, unknown>) : {};
      if (ext.typeId === "oo.signature") {
        const signer = typeof raw.signer === "string" && raw.signer.trim() ? raw.signer.trim() : "签署人";
        const signedAt = typeof raw.signedAt === "string" ? raw.signedAt : "";
        const strokes = Array.isArray(raw.strokes)
          ? raw.strokes.filter((s): s is string => typeof s === "string" && s.trim().length > 0)
          : [];
        const inkColor = typeof raw.inkColor === "string" && /^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(raw.inkColor)
          ? raw.inkColor
          : "#111827";
        const strokeWidth = typeof raw.strokeWidth === "number" && Number.isFinite(raw.strokeWidth)
          ? Math.max(1.2, Math.min(8, raw.strokeWidth))
          : 2.6;
        const [vw, vh] =
          Array.isArray(raw.viewBox)
          && raw.viewBox.length === 2
          && typeof raw.viewBox[0] === "number"
          && typeof raw.viewBox[1] === "number"
          && raw.viewBox[0] > 10
          && raw.viewBox[1] > 10
            ? [raw.viewBox[0], raw.viewBox[1]]
            : [320, 88];
        node.classList.add("block-signature");
        const head = document.createElement("div");
        head.className = "block-signature__head";
        const meta = document.createElement("div");
        meta.className = "block-signature__meta";
        const badge = document.createElement("span");
        badge.className = "block-signature__badge";
        badge.textContent = "电子签名";
        const nameEl = document.createElement("strong");
        nameEl.className = "block-signature__signer";
        nameEl.textContent = signer;
        const dateEl = document.createElement("span");
        dateEl.className = "block-signature__date";
        dateEl.textContent = signedAt ? `签署日期：${signedAt}` : "";
        meta.append(badge, nameEl, dateEl);
        head.append(meta);
        const wrap = document.createElement("div");
        wrap.className = "block-signature__canvas-wrap";
        const svgNS = "http://www.w3.org/2000/svg";
        const svg = document.createElementNS(svgNS, "svg");
        svg.setAttribute("class", "block-signature__svg");
        svg.setAttribute("viewBox", `0 0 ${vw} ${vh}`);
        svg.style.aspectRatio = `${vw} / ${vh}`;
        if (strokes.length > 0) {
          for (const d of strokes) {
            const path = document.createElementNS(svgNS, "path");
            path.setAttribute("d", d);
            path.setAttribute("fill", "none");
            path.setAttribute("stroke", inkColor);
            path.setAttribute("stroke-width", String(strokeWidth));
            path.setAttribute("stroke-linecap", "round");
            path.setAttribute("stroke-linejoin", "round");
            svg.append(path);
          }
        } else {
          const textEl = document.createElementNS(svgNS, "text");
          textEl.setAttribute("x", String(vw / 2));
          textEl.setAttribute("y", String(Math.round(vh * 0.56)));
          textEl.setAttribute("text-anchor", "middle");
          textEl.setAttribute("fill", "#64748b");
          textEl.setAttribute("font-size", "14");
          textEl.textContent = signer;
          svg.append(textEl);
        }
        wrap.append(svg);
        node.append(head, wrap);
        plain.push(`[电子签名] 签署人：${signer}${signedAt ? ` · 日期：${signedAt}` : ""}`);
      } else if (ext.typeId === "oo.formula") {
        const latex = typeof raw.latex === "string" ? raw.latex : "";
        node.textContent = latex ? `$$ ${latex} $$` : "[公式]";
        plain.push(node.textContent);
      } else if (ext.typeId === "oo.countdown") {
        const title = typeof raw.title === "string" ? raw.title : "倒计时";
        const targetDate = typeof raw.targetDate === "string" ? raw.targetDate : "";
        node.textContent = `⏱ ${title}${targetDate ? ` · 目标日期：${targetDate}` : ""}`;
        plain.push(node.textContent);
      } else if (ext.typeId === "oo.control") {
        const label = typeof raw.label === "string" ? raw.label : "文档控件";
        const value = typeof raw.value === "string" ? raw.value : "";
        node.textContent = `【${label}】${value}`;
        plain.push(node.textContent);
      } else if (ext.typeId === "oo.shape") {
        const shape = shapeSettings(raw);
        const fallback = (shape.textBox ? "〔文本框：" : "〔图形：") + (shape.label || shape.preset.name) + "〕";
        if (clipboard) node.textContent = fallback;
        else {
          if (shape.floating && depth===0) {
            const f=shape.floating;
            const w=shape.angle%180 ? shape.height : shape.width;
            const h=shape.angle%180 ? shape.width : shape.height;
            node.dataset.shapeFloating=JSON.stringify(f);
            root.style.isolation="isolate";
            const left=f.alignH==="center"?"calc(50% - "+w/2+"px)":f.alignH==="right"?"calc(100% - "+w+"px)":f.x+"px";
            Object.assign(node.style,{position:"relative",left,top:f.y+"px",
              width:w+"px",maxWidth:"100%",height:h+"px",minHeight:"0",
              margin:"0 0 -"+h+"px",padding:"0",zIndex:String(zIndex(f)),lineHeight:"0"});
          }
          if(shape.wrapSide !== "none") {
            const width = shape.angle % 180 ? shape.height : shape.width;
            Object.assign(node.style, {float:shape.wrapSide,clear:"both",width:width+"px",maxWidth:"calc(100% - 12px)",
              margin:shape.wrapSide==="left"?"0 12px 8px 0":"0 0 8px 12px",breakInside:"avoid"});
          }
          if (depth === 0 && index.sectionIds.has(block.id)) {
            node.dataset.shapeFrame = block.id;
            const edges = connections(block.id,raw.connections)
              .filter(c=>index.sectionIds.get(c.target) === index.sectionIds.get(block.id));
            if (edges.length) {
              node.dataset.frameEdges = JSON.stringify(edges);
              node.dataset.frameStroke = shape.stroke;
            }
          }
          const graphic = shapeSvg(shape);
          if (shape.actionUrl && options.readerAnchors && !preview) {
            const link = document.createElement("a");
            link.href=shape.actionUrl;
            link.target="_blank";
            link.rel="noopener noreferrer";
            link.title="打开链接 · "+new URL(shape.actionUrl).host;
            link.append(graphic);
            node.append(link);
          } else node.append(graphic);
        }
        plain.push(fallback);
      } else {
        node.textContent = "此内容暂无法预览";
      }
    } else {
      // Preserve unsupported payloads rather than silently cutting them away.
      if (clipboard) {
        const raw = JSON.stringify(block);
        node.textContent = raw;
        plain.push(raw);
      } else if (isGroup) {
        if (!preview) continue;
      } else {
        node.textContent = "此内容暂无法预览";
      }
    }
    if (preview && (!block.content || block.data.type === "attachment" || block.data.type === "image")) {
      addObjectReference(node, references.get(block.id));
    }
    container.append(node);
  }
  const notesToRender = includeNotes ? [
    ["脚注", model.pageSemantics.footnotes], ["尾注", model.pageSemantics.endnotes],
  ] as const : [];
  for (const [label, notes] of notesToRender) {
    if (!notes.length) continue;
    const list = document.createElement("ol");
    list.setAttribute("aria-label", label);
    if (!clipboard) { const heading = document.createElement("h3"); heading.textContent = label; root.append(heading); }
    for (const note of notes) {
      const item = document.createElement("li");
      for (const content of note.content) {
        if (preview && item.hasChildNodes()) item.append(document.createElement("br"));
        item.append(clipboard ? richTextToClipboardDom(content) : richTextToDom(content));
      }
      list.append(item);
      plain.push(`${label}：${note.content.map((content) => content.text).join("\n")}`);
    }
    root.append(list);
  }
  if (preview || options.renderText) {
    // An inline reference or download in a preview must never move focus into the editor.
    for (const link of root.querySelectorAll("a")) {
      if (link.hasAttribute("download")) link.removeAttribute("aria-label");
      link.removeAttribute("href");
      link.removeAttribute("target");
      link.removeAttribute("download");
      link.removeAttribute("data-inline-link");
      link.removeAttribute("title");
    }
  }
  return { text: plain.join("\n"), container: root, outline };
}

function addObjectReference(node: HTMLElement, reference: ProjectedReference | undefined) {
  if (!reference) return;
  if (node instanceof HTMLTableElement) {
    const caption = node.createCaption();
    caption.style.captionSide = reference.placement === "before" ? "top" : "bottom";
    caption.textContent = reference.text;
    return;
  }
  const label = document.createElement("span");
  label.textContent = reference.text;
  label.style.gridColumn = "1 / -1";
  if (reference.placement === "before") node.prepend(label);
  else node.append(label);
}

function setPrintBlockLayout(node: HTMLElement, block: DocumentBlock, depth: number, gaps=0) {
  const { indentStart, indentEnd, spacingBefore, spacingAfter, pageBreakBefore, keepLines, wordBreak } = block.presentation;
  node.dataset.blockId = block.id;
  node.dataset.blockKind = block.kind.type;
  if (pageBreakBefore) node.dataset.pageBreakBefore = "true";
  if (keepLines) node.dataset.keepLines = "true";
  if (indentStart || depth) node.style.marginInlineStart = `${depth * 20 + indentStart * 24}px`;
  if (indentEnd) node.style.marginInlineEnd = `${indentEnd * 24}px`;
  if (spacingBefore && !(gaps&OMIT_BEFORE)) node.style.paddingTop = paragraphGapCss(spacingBefore);
  if (spacingAfter && !(gaps&OMIT_AFTER)) node.style.paddingBottom = paragraphGapCss(spacingAfter);
  if (wordBreak) {
    node.style.wordBreak = "break-all";
    node.style.lineBreak = "anywhere";
  }
  if (block.kind.type === "columns" && block.children.length) {
    node.style.display = "grid";
    node.style.gridTemplateColumns = `repeat(${block.children.length}, minmax(0, 1fr))`;
    node.style.gap = "1em";
  }
  if (block.data.type === "code") {
    node.style.fontSize = `${block.data.data.fontSize}px`;
    node.style.tabSize = String(block.data.data.indentWidth);
  }
}

function appendPrintImage(node: HTMLElement, image: HTMLImageElement, data: ImageBlock) {
  const { crop, flipHorizontal, flipVertical } = data.transform;
  const { width, height } = data.size;
  image.style.transform = `scaleX(${flipHorizontal ? -1 : 1}) scaleY(${flipVertical ? -1 : 1})`;
  const frame = document.createElement("span");
  const side = data.placement.wrapSide;
  if (side) {
    Object.assign(node.style, {
      float: side, clear: "both", width: "fit-content", maxWidth: "calc(100% - 12px)",
      margin: side === "left" ? "0 12px 8px 0" : "0 0 8px 12px", breakInside: "avoid",
    });
  }
  frame.dataset.printImageFrame = "";
  frame.style.display = "inline-block";
  frame.style.maxWidth = "100%";
  if (data.placement.offsetX) frame.style.marginInlineStart = `${data.placement.offsetX}px`;
  if (data.placement.offsetY) frame.style.marginTop = `${data.placement.offsetY}px`;
  if (width !== null && height !== null) {
    frame.style.position = "relative";
    frame.style.overflow = "hidden";
    // Scale an explicit crop window as one unit (its source is positioned in percentages).
    frame.style.width = `min(100%, ${width}px, calc(var(--preview-body-height, ${height}px) * ${width / height}))`;
    frame.style.aspectRatio = `${width} / ${height}`;
    const visibleWidth = 1 - crop.left - crop.right;
    const visibleHeight = 1 - crop.top - crop.bottom;
    image.style.position = "absolute";
    image.style.width = `${100 / visibleWidth}%`;
    image.style.height = `${100 / visibleHeight}%`;
    image.style.maxWidth = "none";
    image.style.maxHeight = "none";
    image.style.left = `${-100 * crop.left / visibleWidth}%`;
    image.style.top = `${-100 * crop.top / visibleHeight}%`;
  } else {
    if (width !== null) image.style.width = `${width}px`;
    if (height !== null) image.style.height = `${height}px`;
    image.style.clipPath = `inset(${crop.top * 100}% ${crop.right * 100}% ${crop.bottom * 100}% ${crop.left * 100}%)`;
  }
  frame.append(image);
  node.append(frame);
  if (data.caption) {
    node.style.breakInside = "avoid";
    const caption = document.createElement("figcaption");
    caption.textContent = data.caption;
    node.append(caption);
  }
}

export async function writeDocumentClipboard(payload: DocumentClipboardPayload): Promise<void> {
  if (!navigator.clipboard) throw new Error("无法访问剪贴板，原文已保留。");
  if (typeof ClipboardItem !== "undefined" && navigator.clipboard.write) {
    await navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob([payload.text], { type: "text/plain" }),
      "text/html": new Blob([payload.html], { type: "text/html" }),
    })]);
  } else await navigator.clipboard.writeText(payload.text);
}
