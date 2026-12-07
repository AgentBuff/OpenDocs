import { createContext } from "react";

/** UI command bridge for menus portalled from a block inside a document selection. */
export const DocumentClipboardContext = createContext<{
  isSelected: () => boolean;
  copy: () => Promise<boolean>;
  cut: () => Promise<boolean>;
  paste: (plainOnly?: boolean) => Promise<boolean>;
  clearFormat: () => void;
} | null>(null);
