import type { DocumentPrintSection } from "@open-office/document-engine";
import type {
  DocumentHeaderFooter, HeaderFooterContent, HeaderFooterSegment, PageNumberFormat,
} from "@open-office/schema/artifact";

export type BandVariant = keyof DocumentHeaderFooter;
export type BandKind = "header" | "footer";
export interface BandDraft {
  firstPage: boolean;
  evenPages: boolean;
  header: DocumentHeaderFooter;
  footer: DocumentHeaderFooter;
  start: string;
  format: PageNumberFormat;
}

export const formats: Record<PageNumberFormat, string> = {
  decimal: "1, 2, 3", upperRoman: "I, II, III", lowerRoman: "i, ii, iii", upperLetter: "A, B, C", lowerLetter: "a, b, c",
};

export function bandDraft(section: DocumentPrintSection): BandDraft {
  const empty: DocumentHeaderFooter = { default: { segments: [] }, firstPage: null, evenPages: null };
  return {
    firstPage: !!(section.header?.firstPage || section.footer?.firstPage),
    evenPages: !!(section.header?.evenPages || section.footer?.evenPages),
    header: section.header ?? empty, footer: section.footer ?? empty,
    start: section.pageNumbering?.startAt.toString() ?? "",
    format: section.pageNumbering?.format ?? "decimal",
  };
}

export function bandSignature(section: DocumentPrintSection) {
  return JSON.stringify([section.sectionId, section.rootBlockIds[0], section.header, section.footer, section.pageNumbering]);
}

export function resolveBand(section: Pick<DocumentPrintSection, "header" | "footer">, band: DocumentHeaderFooter, first: boolean, page: number): HeaderFooterContent {
  // Word applies titlePg to both bands, even if just one has a distinct first page.
  if (first && (section.header?.firstPage || section.footer?.firstPage)) return band.firstPage ?? band.default;
  if (page % 2 === 0 && band.evenPages) return band.evenPages;
  return band.default;
}

export function materializeBand(draft: BandDraft, kind: BandKind): DocumentHeaderFooter | null {
  const band = draft[kind];
  const firstPage = draft.firstPage ? band.firstPage : null;
  const evenPages = draft.evenPages ? band.evenPages : null;
  if (!band.default.segments.length && !firstPage?.segments.length && !evenPages?.segments.length) return null;
  return { default: band.default, firstPage, evenPages };
}

export function toggleVariant(draft: BandDraft, key: "firstPage" | "evenPages", value: boolean): BandDraft {
  const next = { ...draft, [key]: value };
  if (!value) return next; // Preserve unsaved overrides until the user applies the change.
  for (const kind of ["header", "footer"] as const) {
    const band = draft[kind];
    next[kind] = { ...band, [key]: band[key] ?? band.default };
  }
  return next;
}

function text(value: string): HeaderFooterSegment {
  return { type: "text", content: { text: value, runs: [] } };
}

// The main text box edits only the prefix. A foreign DOCX may have any
// number of fields and styled runs after that prefix.
export function setBandText(content: HeaderFooterContent, value: string, index = 0): HeaderFooterContent {
  const segments = content.segments.slice();
  const current = segments[index];
  const replacement = value ? [text(value)] : [];
  segments.splice(index, current?.type === "text" ? 1 : 0, ...replacement);
  return { segments };
}

export function toggleBandField(content: HeaderFooterContent, field: "pageNumber" | "pageCount"): HeaderFooterContent {
  const segments = content.segments.slice();
  const number = segments.findIndex(item => item.type === "pageNumber");
  const count = segments.findIndex(item => item.type === "pageCount");
  if ((field === "pageNumber" ? number : count) >= 0) {
    const between = segments[number + 1];
    if (number >= 0 && count === number + 2 && between.type === "text" && between.content.text === " / ") {
      segments.splice(number + 1, 1);
    }
    return { segments: segments.filter(item => item.type !== field) };
  }
  if (field === "pageCount" && number >= 0) segments.splice(number + 1, 0, text(" / "), { type: field });
  else if (field === "pageNumber" && count >= 0) segments.splice(count, 0, { type: field }, text(" / "));
  else segments.push({ type: field });
  return { segments };
}

export function formatPreviewPageNumber(number: number, format: PageNumberFormat): string {
  if (format === "decimal") return String(number);
  let value = "";
  if (format === "upperLetter" || format === "lowerLetter") {
    // Word uses A..Z, AA..ZZ, AAA..ZZZ.
    value = String.fromCharCode(65 + (number - 1) % 26).repeat(Math.ceil(number / 26));
  } else {
    if (number >= 4000) return String(number);
    for (const [amount, glyph] of [[1000,"M"],[900,"CM"],[500,"D"],[400,"CD"],[100,"C"],[90,"XC"],[50,"L"],[40,"XL"],[10,"X"],[9,"IX"],[5,"V"],[4,"IV"],[1,"I"]] as const) {
      while (number >= amount) { value += glyph; number -= amount; }
    }
  }
  return format === "lowerLetter" || format === "lowerRoman" ? value.toLowerCase() : value;
}
