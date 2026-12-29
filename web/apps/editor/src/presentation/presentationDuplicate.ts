import { presentationAttachmentId } from "@open-office/schema";
import type {
  PresentationV5Asset,
  PresentationV5Deck,
  PresentationV5Node,
} from "@open-office/schema";
import type { SemanticCommandInput } from "@open-office/sdk";
import {
  createSlideCommand,
  deckPageSpecCommand,
  deckThemeCommand,
  deleteSlideCommand,
  insertNodeCommand,
  registerPresentationAssetCommand,
  slideBackgroundCommand,
  slideNotesCommand,
  slideTransitionCommand,
  upsertAnimationCommand,
} from "./commands.js";

/**
 * Return every binary asset registered on the source Presentation deck so
 * callers can re-upload assets to the target artifact before submitting clone
 * commands.
 */
export function collectPresentationAssets(deck: PresentationV5Deck): readonly PresentationV5Asset[] {
  return deck.assets ?? [];
}

/**
 * Topologically order nodes on a slide so parent group nodes are always
 * inserted before their children, and connectors (which may reference other
 * nodes on the same slide) are inserted last.
 */
function orderNodesForInsertion(nodes: readonly PresentationV5Node[]): PresentationV5Node[] {
  const byId = new Map(nodes.map((node) => [node.id, node]));
  const depthCache = new Map<string, number>();
  const depthOf = (id: string, stack = new Set<string>()): number => {
    if (depthCache.has(id)) return depthCache.get(id)!;
    if (stack.has(id)) return 0;
    const node = byId.get(id);
    if (!node || !node.parentId || !byId.has(node.parentId)) {
      depthCache.set(id, 0);
      return 0;
    }
    stack.add(id);
    const depth = depthOf(node.parentId, stack) + 1;
    depthCache.set(id, depth);
    return depth;
  };
  return [...nodes].sort((a, b) => {
    const aConn = a.kind.type === "connector" ? 1 : 0;
    const bConn = b.kind.type === "connector" ? 1 : 0;
    if (aConn !== bConn) return aConn - bConn;
    const d = depthOf(a.id) - depthOf(b.id);
    if (d !== 0) return d;
    return a.orderKey.localeCompare(b.orderKey);
  });
}

/**
 * Build canonical semantic commands to faithfully clone an entire
 * PresentationV5Deck (pageSpec, theme, registered assets, every slide,
 * background, notes, transition, nodes with remapped parent/connector/asset
 * IDs, and timeline animations) into a newly created deck artifact.
 */
export function buildDuplicateDeckCommands(
  deck: PresentationV5Deck,
  initialSlideIds: readonly string[] = [],
  assetMap: ReadonlyMap<string, PresentationV5Asset> = new Map(),
  idPrefix = `dup-${Date.now()}`,
): SemanticCommandInput[] {
  const cmds: SemanticCommandInput[] = [];

  cmds.push(deckPageSpecCommand(JSON.parse(JSON.stringify(deck.pageSpec))));
  cmds.push(deckThemeCommand(JSON.parse(JSON.stringify(deck.theme))));

  for (const copiedAsset of assetMap.values()) {
    cmds.push(registerPresentationAssetCommand(copiedAsset));
  }

  deck.slides.forEach((slide, slideIdx) => {
    const newSlideId = `${idPrefix}-slide-${slideIdx}`;
    const orderKey = `${String(slideIdx + 1).padStart(4, "0")}-${idPrefix}`;
    cmds.push(createSlideCommand(newSlideId, orderKey, slideIdx, slide.name || `幻灯片 ${slideIdx + 1}`));

    if (slide.background) {
      cmds.push(slideBackgroundCommand(newSlideId, JSON.parse(JSON.stringify(slide.background))));
    }
    if (slide.notes) {
      cmds.push(slideNotesCommand(newSlideId, slide.notes));
    }
    if (slide.transition) {
      cmds.push(slideTransitionCommand(newSlideId, JSON.parse(JSON.stringify(slide.transition))));
    }

    const orderedNodes = orderNodesForInsertion(slide.nodes);
    const nodeIdMap = new Map<string, string>();
    orderedNodes.forEach((node, nodeIdx) => {
      nodeIdMap.set(node.id, `${idPrefix}-s${slideIdx}-n${nodeIdx}`);
    });

    const insertedNodeIds = new Set<string>();
    let insertIndex = 0;
    for (const sourceNode of orderedNodes) {
      if (sourceNode.kind.type === "image" && !assetMap.has(sourceNode.kind.data.assetId)) {
        // Skip image nodes whose source binary could not be re-uploaded so the
        // target deck stays schema-valid instead of rejecting the transaction.
        continue;
      }
      const cloned = JSON.parse(JSON.stringify(sourceNode)) as PresentationV5Node;
      cloned.id = nodeIdMap.get(sourceNode.id)!;
      cloned.parentId = sourceNode.parentId ? (nodeIdMap.get(sourceNode.parentId) ?? null) : null;
      if (cloned.kind.type === "image") {
        const mapped = assetMap.get(cloned.kind.data.assetId);
        if (mapped) {
          cloned.kind.data.assetId = mapped.assetId;
          const source = cloned.kind.data.originalAssetId;
          if (source && !assetMap.has(source)) throw new Error("原始图片复制失败，无法生成完整副本");
          cloned.kind.data.originalAssetId = source ? assetMap.get(source)!.assetId : mapped.originalAssetId;
        }
      } else if (cloned.kind.type === "embed") {
        const attachment = presentationAttachmentId(cloned.kind.data.source);
        if (attachment !== null) {
          const mapped = assetMap.get(attachment);
          if (!mapped) throw new Error("附件复制失败，无法生成完整副本");
          cloned.kind.data.source = "agentbuff-asset:" + mapped.assetId;
        }
        if (cloned.kind.data.posterAssetId) cloned.kind.data.posterAssetId = assetMap.get(cloned.kind.data.posterAssetId)?.assetId ?? null;
      } else if (cloned.kind.type === "connector") {
        if (cloned.kind.data.start.type === "node") {
          const target = nodeIdMap.get(cloned.kind.data.start.value.nodeId);
          if (!target || !insertedNodeIds.has(target)) continue;
          cloned.kind.data.start.value.nodeId = target;
        }
        if (cloned.kind.data.end.type === "node") {
          const target = nodeIdMap.get(cloned.kind.data.end.value.nodeId);
          if (!target || !insertedNodeIds.has(target)) continue;
          cloned.kind.data.end.value.nodeId = target;
        }
      }
      cmds.push(insertNodeCommand(newSlideId, cloned, insertIndex));
      insertedNodeIds.add(cloned.id);
      insertIndex += 1;
    }

    (slide.timeline?.entries ?? []).forEach((entry, animIdx) => {
      const mappedTarget = nodeIdMap.get(entry.targetNodeId);
      if (!mappedTarget || !insertedNodeIds.has(mappedTarget)) return;
      const clonedEntry = JSON.parse(JSON.stringify(entry)) as typeof entry;
      clonedEntry.id = `${idPrefix}-s${slideIdx}-a${animIdx}`;
      clonedEntry.targetNodeId = mappedTarget;
      cmds.push(upsertAnimationCommand(newSlideId, clonedEntry));
    });
  });

  if (deck.slides.length > 0) {
    for (const oldId of initialSlideIds) {
      cmds.push(deleteSlideCommand(oldId));
    }
  }

  return cmds;
}
