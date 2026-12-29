import { describe, expect, it } from "vitest";
import type { DocumentPrintSection } from "@open-office/document-engine";
import type { HeaderFooterContent } from "@open-office/schema/artifact";
import {
  bandDraft, formatPreviewPageNumber, materializeBand, resolveBand, setBandText, toggleBandField, toggleVariant,
} from "../src/runtime/sectionBands.js";

const text = (value: string): HeaderFooterContent => setBandText({ segments: [] }, value);
const header = { default: text("regular"), firstPage: null, evenPages: text("even") };
const section: DocumentPrintSection = {
  sectionId: "intro", rootBlockIds: ["start"], pageSetup: null, pageNumbering: null,
  header, footer: { default: text("foot"), firstPage: text(""), evenPages: null },
};

describe("section header and footer settings", () => {
  it("resolves an explicitly blank first page and its paired header before even-page rules", () => {
    expect(resolveBand(section, section.footer!, true, 2)).toEqual(text(""));
    expect(resolveBand(section, header, true, 2)).toEqual(text("regular"));
    expect(resolveBand(section, header, false, 2)).toEqual(text("even"));
    expect(resolveBand({ ...section, footer: null }, header, true, 2)).toEqual(text("even"));
  });
  it("keeps draft overrides through toggles, removes them on apply and omits empty bands", () => {
    const hidden = toggleVariant(bandDraft(section), "evenPages", false);
    expect(materializeBand(hidden, "header")?.evenPages).toBeNull();
    expect(materializeBand(toggleVariant(hidden, "evenPages", true), "header")).toEqual(header);
    expect(materializeBand(bandDraft({ ...section, header: null }), "header")).toBeNull();
  });
  it("preserves surrounding text and the second field when inserting or removing a page number", () => {
    const count = toggleBandField(text("Summary "), "pageCount");
    const original = { segments: [...count.segments, ...text(" pages").segments] };
    const both = toggleBandField(original, "pageNumber");
    expect(both.segments.map(item => item.type)).toEqual(["text", "pageNumber", "text", "pageCount", "text"]);
    expect(toggleBandField(both, "pageNumber")).toEqual(original);
    expect(setBandText(both, "Index ").segments.slice(1)).toEqual(both.segments.slice(1));
    expect(setBandText(both, "", 4).segments).toEqual(both.segments.slice(0, 4));
    expect(both.segments[4]).toBe(original.segments[2]);
  });
  it("formats roman and repeating alphabetic labels beyond the first alphabet", () => {
    expect(formatPreviewPageNumber(49, "lowerRoman")).toBe("xlix");
    expect(formatPreviewPageNumber(28, "upperLetter")).toBe("BB");
    expect(formatPreviewPageNumber(53, "lowerLetter")).toBe("aaa");
  });
});
