import { connections } from "../blocks/shapes/connections.js";
import type { DocumentBlock, DocumentModel } from "@open-office/schema/artifact";

export interface DuplicateCommandEntry {
  commandId: string;
  typeId: string;
  payload: unknown;
}

/**
 * Collect every distinct binary asset ID referenced by a DocumentModel's blocks
 * (images and attachments) so callers can copy assets before submitting the
 * cloned document transaction.
 */
export function collectDocumentAssetIds(model: DocumentModel): string[] {
  const seen = new Set<string>();
  for (const block of model.blocks) {
    if (block.data.type === "image") {
      if (block.data.data.assetId) seen.add(block.data.data.assetId);
      if (block.data.data.originalAssetId) seen.add(block.data.data.originalAssetId);
    } else if (block.data.type === "table") {
      for (const row of block.data.data.rows) for (const cell of row.cells)
        for (const image of cell.images ?? []) seen.add(image.assetId);
    } else if (block.data.type === "attachment" && block.data.data.assetId) {
      seen.add(block.data.data.assetId);
    }
  }
  return [...seen];
}

/**
 * Build the canonical semantic command sequence to clone a DocumentModel into a
 * freshly created document artifact. Preserves the full recursive block tree,
 * pageSetup, sections (headers/footers/page numbering), footnotes, endnotes,
 * bookmarks, captions, and cross-references with freshly allocated IDs.
 */
export function buildDuplicateDocumentCommands(
  model: DocumentModel,
  initialRootId?: string | null,
  assetIdMap: ReadonlyMap<string, string> = new Map(),
  idPrefix = `copy-${Date.now()}`,
): DuplicateCommandEntry[] {
  const byId = new Map(model.blocks.map((block) => [block.id, block]));
  const shapeCopies = new Map<string, Record<string, unknown>>();
  const blockIdMap = new Map<string, string>();
  const commands: DuplicateCommandEntry[] = [];
  let seq = 0;

  const cloneRecursive = (sourceId: string, parentId: string | null, index: number) => {
    const sourceBlock = byId.get(sourceId);
    if (!sourceBlock) return;
    const newId = `${idPrefix}-b${seq++}`;
    blockIdMap.set(sourceId, newId);

    const cloned = JSON.parse(JSON.stringify(sourceBlock)) as DocumentBlock;
    cloned.id = newId;
    cloned.children = [];
    if (cloned.data.type === "extension" && cloned.data.data.typeId === "oo.shape") {
      const raw = cloned.data.data.raw;
      if (raw && typeof raw === "object") shapeCopies.set(sourceId, raw as Record<string, unknown>);
    }
    if (cloned.data.type === "image") {
      if (assetIdMap.has(cloned.data.data.assetId)) {
        cloned.data.data.assetId = assetIdMap.get(cloned.data.data.assetId)!;
      }
      if (cloned.data.data.originalAssetId && assetIdMap.has(cloned.data.data.originalAssetId)) {
        cloned.data.data.originalAssetId = assetIdMap.get(cloned.data.data.originalAssetId)!;
      }
    } else if (cloned.data.type === "table") {
      for (const row of cloned.data.data.rows) for (const cell of row.cells)
        for (const image of cell.images ?? []) image.assetId = assetIdMap.get(image.assetId) ?? image.assetId;
    } else if (cloned.data.type === "attachment" && assetIdMap.has(cloned.data.data.assetId)) {
      cloned.data.data.assetId = assetIdMap.get(cloned.data.data.assetId)!;
    }

    commands.push({
      commandId: `cmd-block-${seq}`,
      typeId: "document.insertBlock",
      payload: { type: "insertBlock", block: cloned, parentId, index },
    });

    sourceBlock.children.forEach((childId, childIndex) => {
      cloneRecursive(childId, newId, childIndex);
    });
  };

  model.root.forEach((rootId, rootIndex) => {
    cloneRecursive(rootId, null, rootIndex);
  });

  // Forward references can only be resolved after visiting every block.
  for (const [source, raw] of shapeCopies) {
    const ids = raw.groupMembers;
    if (Array.isArray(ids)) {
      if (ids.includes(source) && ids.every(id => shapeCopies.has(id)))
        raw.groupMembers = ids.map(id => blockIdMap.get(id));
      else delete raw.groupMembers;
    }
    const links = connections(source, raw.connections).filter(c => shapeCopies.has(c.target));
    if (links.length) raw.connections = links.map(c => ({...c, source:blockIdMap.get(source), target:blockIdMap.get(c.target)}));
    else delete raw.connections;
  }

  if (initialRootId && commands.length > 0) {
    commands.push({
      commandId: "cmd-del-initial",
      typeId: "document.deleteBlock",
      payload: { type: "deleteBlock", blockId: initialRootId },
    });
  }

  if (model.pageSetup) {
    commands.push({
      commandId: "cmd-page-setup",
      typeId: "document.setPageSetup",
      payload: { type: "setPageSetup", pageSetup: JSON.parse(JSON.stringify(model.pageSetup)) },
    });
  }

  if (model.pageSemantics?.defaultTabStopTwips !== undefined) {
    commands.push({
      commandId: "cmd-default-tabs",
      typeId: "document.setDefaultTabStop",
      payload: { type: "setDefaultTabStop", twips: model.pageSemantics.defaultTabStopTwips },
    });
  }
  const appearance = model.pageSemantics?.appearance;
  if (appearance) {
    commands.push({
      commandId: "cmd-page-appearance",
      typeId: "document.setPageAppearance",
      payload: {
        type: "setPageAppearance",
        appearance: { ...appearance, watermark: appearance.watermark ? { ...appearance.watermark } : null },
      },
    });
  }

  const refIdMap = new Map<string, string>();
  model.references?.bookmarks.forEach((bookmark, idx) => {
    const mappedBlockId = blockIdMap.get(bookmark.blockId);
    if (!mappedBlockId) return;
    const newBookmarkId = `${idPrefix}-bm-${idx}`;
    refIdMap.set(bookmark.id, newBookmarkId);
    commands.push({
      commandId: `cmd-bm-${idx}`,
      typeId: "document.upsertBookmark",
      payload: {
        type: "upsertBookmark",
        bookmark: { ...bookmark, id: newBookmarkId, blockId: mappedBlockId },
      },
    });
  });

  model.references?.captions.forEach((caption, idx) => {
    const mappedBlockId = blockIdMap.get(caption.blockId);
    const mappedTargetId = blockIdMap.get(caption.targetBlockId);
    if (!mappedBlockId || !mappedTargetId) return;
    const newCaptionId = `${idPrefix}-cap-${idx}`;
    refIdMap.set(caption.id, newCaptionId);
    commands.push({
      commandId: `cmd-cap-${idx}`,
      typeId: "document.upsertCaption",
      payload: {
        type: "upsertCaption",
        caption: {
          ...caption,
          id: newCaptionId,
          blockId: mappedBlockId,
          targetBlockId: mappedTargetId,
        },
      },
    });
  });

  model.references?.crossReferences.forEach((ref, idx) => {
    const mappedBlockId = blockIdMap.get(ref.blockId);
    const mappedTargetId = refIdMap.get(ref.targetId);
    if (!mappedBlockId || !mappedTargetId) return;
    commands.push({
      commandId: `cmd-xref-${idx}`,
      typeId: "document.upsertCrossReference",
      payload: {
        type: "upsertCrossReference",
        reference: {
          ...ref,
          id: `${idPrefix}-xref-${idx}`,
          blockId: mappedBlockId,
          targetId: mappedTargetId,
        },
      },
    });
  });

  model.pageSemantics?.sections.forEach((section, idx) => {
    const mappedStart = blockIdMap.get(section.startBlockId);
    if (!mappedStart) return;
    const clonedSection = JSON.parse(JSON.stringify(section)) as typeof section;
    clonedSection.id = `${idPrefix}-sec-${idx}`;
    clonedSection.startBlockId = mappedStart;
    commands.push({
      commandId: `cmd-sec-${idx}`,
      typeId: "document.upsertSection",
      payload: { type: "upsertSection", section: clonedSection, index: idx },
    });
  });

  model.pageSemantics?.footnotes.forEach((note, idx) => {
    const mappedBlockId = blockIdMap.get(note.anchor.blockId);
    if (!mappedBlockId) return;
    const clonedNote = JSON.parse(JSON.stringify(note)) as typeof note;
    clonedNote.id = `${idPrefix}-fn-${idx}`;
    clonedNote.anchor.blockId = mappedBlockId;
    commands.push({
      commandId: `cmd-fn-${idx}`,
      typeId: "document.upsertNote",
      payload: { type: "upsertNote", noteKind: "footnote", note: clonedNote },
    });
  });

  model.pageSemantics?.endnotes.forEach((note, idx) => {
    const mappedBlockId = blockIdMap.get(note.anchor.blockId);
    if (!mappedBlockId) return;
    const clonedNote = JSON.parse(JSON.stringify(note)) as typeof note;
    clonedNote.id = `${idPrefix}-en-${idx}`;
    clonedNote.anchor.blockId = mappedBlockId;
    commands.push({
      commandId: `cmd-en-${idx}`,
      typeId: "document.upsertNote",
      payload: { type: "upsertNote", noteKind: "endnote", note: clonedNote },
    });
  });

  return commands;
}
