import { createContext } from "react";
import type { BlockTextRange } from "../blocks/behaviors/textInputCommands.js";
import type { BlockTextSelection } from "../utils/blockSelection.js";

/** Captured view coordinates for opening existing document formatting surfaces. */
export interface DocumentMenuSelection {
  blockId: string;
  range: BlockTextRange | null;
  ranges: BlockTextSelection[];
  wholeDocument: boolean;
}

export const DocumentContextMenuContext = createContext<{
  paragraph: (selection: DocumentMenuSelection) => void;
  font: (selection: DocumentMenuSelection) => void;
  review: (selection: DocumentMenuSelection) => void;
  link: (selection: DocumentMenuSelection) => void;
  openLinkBlock?: (blockId: string) => void;
  references: (selection: DocumentMenuSelection, kind?: "bookmark" | "caption") => void;
} | null>(null);
