import type { DocumentBlock } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { insertCodeAndFocus } from "./blockContinuation.js";
import { focusBlock } from "../focus.js";

export interface GutterActionsInput {
  block: DocumentBlock;
  listType: "ordered" | "bullet" | null;
  session: BlockSessionApi;
  closeMenu: () => void;
  openLinkBlock?: (blockId: string) => void;
}

export interface GutterActions {
  onInsert: () => void;
  onDelete: () => void;
  onKind: (kind: Parameters<BlockSessionApi["convertBlock"]>[1]) => void;
  onAlignment: (align: Parameters<BlockSessionApi["setBlockPresentation"]>[1] extends { align?: infer A } ? A : never) => void;
  onList: (type: "ordered" | "bullet") => void;
  onLink: () => void;
  onInsertTable: (rows: number, columns: number) => void;
  onInsertImage: (file: File) => Promise<void>;
  onInsertAttachment: (file: File) => Promise<void>;
  onInsertQuote: () => void;
  onInsertCallout: () => void;
  onInsertTodo: () => void;
  onInsertCode: () => void;
  onDivider: () => void;
  onInsertFormula: () => void;
  onInsertToc: () => void;
  onInsertCountdown: () => void;
  onInsertPageBreak: () => void;
  onDuplicate: () => void;
  onMoveUp: () => void;
  onMoveDown: () => void;
}

/**
 * Owns every gutter menu action as one behavior module. BlockNode stays a DOM
 * projection: it passes session callbacks through without embedding menu
 * semantics, so adding a gutter action never grows the renderer.
 */
export function createGutterActions({ block, listType, session, closeMenu, openLinkBlock }: GutterActionsInput): GutterActions {
  const insertAfter = (payload?: Parameters<BlockSessionApi["insertAfter"]>[1]) => {
    session.insertAfter(block.id, payload);
    closeMenu();
  };
  const defaultTargetDate = () => {
    const d = new Date(Date.now() + 7 * 86_400_000);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  };
  return {
    onInsert: () => {
      const nextId = session.insertAfter(block.id);
      closeMenu();
      if (nextId) requestAnimationFrame(() => focusBlock(nextId));
    },
    onDelete: () => { session.deleteBlock(block.id); closeMenu(); },
    onKind: (kind) => { session.formatParagraphs([block.id], { type: "style", kind }); closeMenu(); },
    onAlignment: (nextAlign) => { session.setBlockPresentation(block.id, { align: nextAlign, wordBreak: false }); closeMenu(); },
    onList: (type) => { session.setBlockPresentation(block.id, { listType: listType === type ? null : type }); closeMenu(); },
    onLink: () => {
      closeMenu();
      if (openLinkBlock) {
        openLinkBlock(block.id);
        return;
      }
      const nextId = session.insertLinkAfter(block.id, "https://example.com", "参考链接");
      if (nextId) session.setActiveBlock(nextId);
    },
    onInsertTable: (rows, columns) => { session.insertTableAfter(block.id, rows, columns); closeMenu(); },
    onInsertAttachment: async (file) => {
      closeMenu();
      const attachmentId = await session.insertAttachmentAfter(block.id, file);
      if (attachmentId) session.setActiveBlock(attachmentId);
    },
    onInsertImage: async (file) => {
      closeMenu();
      const imageId = await session.insertPastedImage(block.id, file);
      if (imageId) session.setActiveBlock(imageId);
    },
    onInsertQuote: () => insertAfter({ type: "quote" }),
    onInsertCallout: () => insertAfter({ type: "callout" }),
    onInsertTodo: () => insertAfter({ type: "todo" }),
    onInsertCode: () => { closeMenu(); insertCodeAndFocus(session, block.id); },
    onDivider: () => insertAfter({ type: "divider" }),
    onInsertFormula: () => {
      const nextId = session.insertExtensionAfter(block.id, "oo.formula", { latex: "x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}" });
      closeMenu();
      if (nextId) session.setActiveBlock(nextId);
    },
    onInsertToc: () => {
      const nextId = session.insertExtensionAfter(block.id, "oo.toc", {});
      closeMenu();
      if (nextId) session.setActiveBlock(nextId);
    },
    onInsertCountdown: () => {
      const nextId = session.insertExtensionAfter(block.id, "oo.countdown", {
        title: "距离项目里程碑",
        targetDate: defaultTargetDate(),
      });
      closeMenu();
      if (nextId) session.setActiveBlock(nextId);
    },
    onInsertPageBreak: () => {
      const nextId = session.insertPageBreakAfter(block.id);
      closeMenu();
      if (nextId) requestAnimationFrame(() => focusBlock(nextId));
    },
    onDuplicate: () => {
      const nextId = session.duplicateBlock(block.id);
      closeMenu();
      if (nextId) session.setActiveBlock(nextId);
    },
    onMoveUp: () => { session.moveBlockByOffset(block.id, -1); closeMenu(); },
    onMoveDown: () => { session.moveBlockByOffset(block.id, 1); closeMenu(); },
  };
}
