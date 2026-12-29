import type { ArtifactPageSetup, DocumentCommand, DocumentSection } from "@open-office/schema/artifact";
import { materializeBand, type BandDraft } from "./sectionBands.js";

type Paper = Partial<ArtifactPageSetup>;
export type SectionDraft = {
  paper?: Paper;
  layout?: Pick<DocumentSection, "columns" | "breakType">;
  bands?: BandDraft;
};
export type PageSetupDraft = {
  revision: number;
  paper?: Paper;
  sections: Record<number, SectionDraft>;
};

// Preserve the order of global and section-specific edits. A later global
// margin preset overrides that margin in all sections, but leaves other fields alone.
export function patchPaper(draft: PageSetupDraft, index: number, patch: Paper): PageSetupDraft {
  const sections = { ...draft.sections };
  if (index >= 0) {
    sections[index] = { ...sections[index], paper: { ...sections[index]?.paper, ...patch } };
    return { ...draft, sections };
  }
  for (const [i, section] of Object.entries(sections)) {
    if (section.paper) sections[Number(i)] = { ...section, paper: { ...section.paper, ...patch } };
  }
  return { ...draft, sections, paper: { ...draft.paper, ...patch } };
}

function validatePaper(value: ArtifactPageSetup) {
  if (value.marginTop + value.marginBottom >= value.height || value.marginLeft + value.marginRight >= value.width)
    throw new Error("两侧页边距之和须小于纸张尺寸，请调整后再应用。");
}

export function pageSetupCommands(draft: PageSetupDraft, setup: ArtifactPageSetup, sections: DocumentSection[],
  firstBlock: string | undefined, revision: number): DocumentCommand[] {
  if (draft.revision !== revision) throw new Error("文档已有新版本，请取消本次设置并重新核对。");
  const commands: DocumentCommand[] = [];
  const pageSetup = { ...setup, ...draft.paper };
  validatePaper(pageSetup);
  if (draft.paper) commands.push({ type: "setPageSetup", pageSetup });
  if (Object.keys(draft.sections).some(i => Number(i) >= Math.max(1, sections.length)))
    throw new Error("文档分节已变更，请重新核对。");
  for (let index = 0; index < Math.max(1, sections.length); index++) {
    const section = sections[index];
    const edit = draft.sections[index];
    if (!edit && !(section?.pageSetup && draft.paper)) continue;
    const startBlockId = section?.startBlockId ?? firstBlock;
    if (!startBlockId) throw new Error("未找到节首段落。");
    const next: DocumentSection = {
      ...(section ?? {id: "section-" + crypto.randomUUID(), startBlockId, header: null, footer: null, pageNumbering: null}),
      ...edit?.layout,
      pageSetup: section?.pageSetup || edit?.paper
        ? { ...(section?.pageSetup ?? setup), ...draft.paper, ...edit?.paper } : null,
    };
    if (next.pageSetup) validatePaper(next.pageSetup);
    if (edit?.bands) {
      const bands = edit.bands, start = Number(bands.start);
      if (bands.start && (!Number.isInteger(start) || start < 1 || start > 1000000))
        throw new Error("第 " + (index + 1) + " 节的起始页码应为 1 到 1000000 的整数。");
      next.header = materializeBand(bands, "header");
      next.footer = materializeBand(bands, "footer");
      next.pageNumbering = bands.start || bands.format !== "decimal" ? { startAt: start || 1, format: bands.format } : null;
    }
    commands.push({type: "upsertSection", section: next, index});
  }
  return commands;
}
