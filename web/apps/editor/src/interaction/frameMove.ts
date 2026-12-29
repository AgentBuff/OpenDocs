import type { DocumentCommand, DocumentModel } from "@open-office/schema/artifact";

// A section starts at a stable block id. Moving the first frame must leave the
// section settings attached to the content remaining on the original page.
export function frameMoveCommands(model: Pick<DocumentModel, "root" | "pageSemantics">, frame: string, target: string, after: boolean): DocumentCommand[] | null {
  const { root, pageSemantics: { sections } } = model;
  const from = root.indexOf(frame);
  const to = root.indexOf(target);
  if (from < 0 || to < 0 || from === to) return [];
  const commands: DocumentCommand[] = [];
  const index = to + Number(after) - Number(from < to);
  if (index !== from) commands.push({ type: "moveBlock", blockId: frame, parentId: null, index });
  const source = sections.findIndex(section => section.startBlockId === frame);
  if (source >= 0) {
    const next = root[from + 1];
    if (!next || next === sections[source + 1]?.startBlockId) return null;
    if (next !== target || after) {
      commands.push({ type: "upsertSection", index: source, section: { ...sections[source]!, startBlockId: next } });
    }
  }
  if (!after) {
    const destination = sections.findIndex(section => section.startBlockId === target);
    if (destination >= 0) {
      commands.push({ type: "upsertSection", index: destination, section: { ...sections[destination]!, startBlockId: frame } });
    }
  }
  return commands;
}
