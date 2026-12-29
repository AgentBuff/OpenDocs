import type { DocumentPrintSection } from "@open-office/document-engine";
import type { SectionBreak } from "@open-office/schema/artifact";

export const breaks: Record<SectionBreak, string> = {
  nextColumn: "分栏符", nextPage: "下一页分节符", continuous: "连续分节符",
  evenPage: "偶数页分节符", oddPage: "奇数页分节符",
};

export function parityBlank(type: SectionBreak | undefined, physicalPage: number) {
  return physicalPage > 1 && ((type === "oddPage" && physicalPage % 2 === 0) ||
    (type === "evenPage" && physicalPage % 2 === 1));
}

export interface FlowSection extends DocumentPrintSection {
  columnStarts: Set<string>;
  fullWidth: Set<string>;
}

// A shared page has one set of bands and dimensions. Fall back to a fresh
// sheet where the new section needs its own geometry, bands or numbering.
function sheet(section: DocumentPrintSection) {
  return JSON.stringify([section.pageSetup, section.appearance?.shading ?? "#FFFFFF",
    section.appearance?.watermark ?? null, section.header, section.footer]);
}

export function sectionFlows(sections: readonly DocumentPrintSection[], isGraphic: (id: string) => boolean): FlowSection[] {
  const result: FlowSection[] = [];
  for (const section of sections) {
    const previous = result.at(-1);
    const column = section.breakType === "nextColumn";
    if (previous && (section.breakType === "continuous" || column) &&
      (!column || (section.appearance?.columns ?? "single") !== "single") &&
      !section.pageNumbering &&
      sheet(previous) === sheet(section)) {
      const before = previous.appearance?.columns ?? "single";
      const after = section.appearance?.columns ?? "single";
      const firstGraphic = !column && before === "single" && after !== "single" && previous.rootBlockIds.every(isGraphic);
      const nextGraphic = !column && after === "single" && before !== "single" && section.rootBlockIds.every(isGraphic);
      if (firstGraphic || nextGraphic || JSON.stringify(before) === JSON.stringify(after)) {
        if (firstGraphic) {
          previous.appearance = section.appearance;
          for (const id of previous.rootBlockIds) previous.fullWidth.add(id);
        }
        if (column) previous.columnStarts.add(section.rootBlockIds[0]);
        for (const id of section.rootBlockIds) {
          if (nextGraphic) previous.fullWidth.add(id);
          previous.rootBlockIds.push(id);
        }
        continue;
      }
    }
    result.push({ ...section, rootBlockIds: section.rootBlockIds.slice(), columnStarts: new Set(), fullWidth: new Set() });
  }
  return result;
}

export function columnBands(ids: readonly string[], wide: ReadonlySet<string>) {
  const bands: string[][] = [];
  for (const id of ids) {
    const last = bands.at(-1);
    if (last && !wide.has(id) && !wide.has(last[0]!)) last.push(id);
    else bands.push([id]);
  }
  return bands;
}
