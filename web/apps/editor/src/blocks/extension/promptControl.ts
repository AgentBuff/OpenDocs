import type { DocumentBlock } from "@open-office/schema/artifact";

/** Only an existing text prompt with a string value can be filled under protection. */
export function promptControl(block: DocumentBlock | null | undefined) {
  if (block?.kind.type !== "extension" || block.kind.typeId !== "oo.control"
    || block.data.type !== "extension" || block.data.data.typeId !== "oo.control") return null;
  const raw = block.data.data.raw;
  return raw && typeof raw === "object" && "controlKind" in raw && raw.controlKind === "prompt"
    && "value" in raw && typeof raw.value === "string" ? raw : null;
}
