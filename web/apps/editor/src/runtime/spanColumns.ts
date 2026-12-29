import type { DocumentCommand, DocumentModel, DocumentSection } from "@open-office/schema/artifact";

// Word represents a full-width object in a multi-column flow by a pair of
// continuous section breaks. Preserve any user-defined boundary after the object.
export function spanColumnCommands(model: DocumentModel, id: string, newId: () => string): DocumentCommand[] {
  const index = model.root.indexOf(id);
  const kind = model.blocks.find(block => block.id === id)?.kind.type;
  if (index < 0 || (kind !== "image" && kind !== "table")) return [];
  const { sections, appearance } = model.pageSemantics;
  const preceding = new Set(model.root.slice(0, index + 1));
  let at = Math.max(0, sections.length - 1);
  while (at > 0 && !preceding.has(sections[at]!.startBlockId)) at--;
  const current = sections[at];
  if ((current?.columns ?? appearance?.columns ?? "single") === "single") return [];
  const base: DocumentSection = current ?? {
    id: newId(), startBlockId: model.root[0]!, pageSetup: null, pageNumbering: null, header: null, footer: null,
  };
  const after = model.root[index + 1];
  const splitAfter = after && sections[at + 1]?.startBlockId !== after;
  const commands: DocumentCommand[] = [];
  const put = (section: DocumentSection) => commands.push({type:"upsertSection", index:at++, section});
  const split = (startBlockId: string): DocumentSection => ({
    ...base, startBlockId, id:newId(), breakType:"continuous", pageNumbering:null,
  });
  if (base.startBlockId === id) {
    // A forced column break depends on the original column count.
    if (base.breakType === "nextColumn") return [];
    put({...base, columns:"single"});
  } else {
    if (!current) put(base);
    else at++;
    put({...split(id), columns:"single"});
  }
  if (splitAfter) put(split(after));
  return commands;
}
