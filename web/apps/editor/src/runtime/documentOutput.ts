import { createContext } from "react";
import type { ArtifactPageSetup } from "@open-office/schema/artifact";

export const DocumentPrintContext = createContext(false);

// A document may have one drawing layer per section or per preview sheet.
// Keep one native print lifecycle and release it with the last subscriber.
const printLayouts = new Set<{ before: () => void; after: () => void }>();
function preparePrint() {
  for (const layout of printLayouts) layout.before();
}
function finishPrint() {
  for (const layout of printLayouts) layout.after();
}
export function watchPrintLayout(before: () => void, after: () => void) {
  const layout = { before, after };
  if (!printLayouts.size) {
    window.addEventListener("beforeprint", preparePrint);
    window.addEventListener("afterprint", finishPrint);
  }
  printLayouts.add(layout);
  return () => {
    printLayouts.delete(layout);
    if (!printLayouts.size) {
      window.removeEventListener("beforeprint", preparePrint);
      window.removeEventListener("afterprint", finishPrint);
    }
  };
}

/** A named page keeps each section's paper size and margins across physical page breaks. */
export function documentPrintPageRules(sections: readonly { pageSetup: ArtifactPageSetup | null }[]): string {
  return sections.map(({ pageSetup }, index) => {
    if (!pageSetup) return "";
    const { width, height, marginTop, marginRight, marginBottom, marginLeft } = pageSetup;
    return `@page ooSection${index} {size:${width}pt ${height}pt;margin:${marginTop}pt ${marginRight}pt ${marginBottom}pt ${marginLeft}pt;}`;
  }).join("\n");
}

const docxLossNames: Record<string, string> = {
  attachmentBinary: "附件文件内容（仅导出文件名）",
  tableColorOpacity: "表格颜色透明度", todoState: "待办状态", linkTarget: "链接块目标",
  calloutStyle: "提示框样式", structuralContainer: "容器结构", extensionBlock: "扩展块（签名/控件等已适配导出）", unknownKind: "扩展块",
  sectionBreaks: "分节", headerFooterVariants: "页眉页脚变体", footnotes: "脚注", endnotes: "尾注",
};
export function describeDocxLosses(header: string | null): string | null {
  if (!header) return null;
  const items = header.split(",").map(item => {
    const [name, count] = item.split(":");
    return `${Object.hasOwn(docxLossNames, name) ? docxLossNames[name] : name}（${count} 处）`;
  });
  return `已导出 DOCX。以下内容在 Word 中可能与原文不同：${items.join("、")}。`;
}
