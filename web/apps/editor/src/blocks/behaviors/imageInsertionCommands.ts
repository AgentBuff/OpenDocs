import { defaultImageTransform, type DocumentCommand, type DocumentModel } from "@open-office/schema/artifact";
import type { BlockTextRange, TextCommandProjection } from "./textInputCommands.js";
import { buildTextReplacementCommands } from "./textReplacementCommands.js";

/** Insert an image at a captured text range through one canonical structural batch. */
export function buildImageSelectionInsertCommands({
  projection, selection, pageSemantics, imageBlockId, suffixBlockId, assetId, alt,
}: {
  projection: TextCommandProjection;
  selection: BlockTextRange;
  pageSemantics: DocumentModel["pageSemantics"];
  imageBlockId: string;
  suffixBlockId: string;
  assetId: string;
  alt: string;
}): DocumentCommand[] | null {
  const first = projection.getBlock(selection.start.blockId);
  const last = projection.getBlock(selection.end.blockId);
  const location = projection.findLocation(selection.start.blockId);
  if (!first?.content || !last?.content || !location) return null;
  const plan = buildTextReplacementCommands({
    projection, selection, pageSemantics, content: [{ text: "", runs: [] }, { text: "", runs: [] }], createBlockId: () => suffixBlockId,
  });
  if (!plan) return null;
  const commands = plan.commands.map((command): DocumentCommand => command.type === "insertBlock" && command.block.id === suffixBlockId
    ? { ...command, block: { ...command.block, kind: last.kind, data: last.data, presentation: { ...last.presentation, pageBreakBefore: false } } }
    : command);
  if (first.id === last.id) first.children.forEach((blockId, index) => {
    commands.push({ type: "moveBlock", blockId, parentId: suffixBlockId, index });
  });
  commands.push({
    type: "insertBlock", parentId: location.parentId, index: location.index + 1,
    block: {
      id: imageBlockId, kind: { type: "image" }, content: null, children: [],
      presentation: { ...first.presentation, list: null, namedStyle: null, pageBreakBefore: false },
      data: { type: "image", data: { assetId, alt, originalAssetId: null, transform: defaultImageTransform(), size: { width: null, height: null, lockAspectRatio: true }, placement: { offsetX: 0, offsetY: 0 }, caption: "" } },
    },
  });
  return commands;
}
