import { describe, it, expect } from "vitest";
import { pageBudget, rangePages } from "../src/pdf/pdfTools.js";

describe("PDF image export", () => {
  it("deduplicates ranges without sorting the requested pages", () => {
    expect(rangePages("3，1–4, 5 - 6,3", 6)).toEqual([3, 1, 2, 4, 5, 6]);
  });
  it.each(["", "3,", "0", "-2", "1–7", "2-1", "1.5", "1–2-3"])("rejects invalid range %s", input => {
    expect(() => rangePages(input, 6)).toThrow();
  });
  it("bounds both pixel count and side length", () => {
    expect(() => pageBudget(7000, 4000)).not.toThrow();
    expect(() => pageBudget(7001, 4000)).toThrow();
    expect(() => pageBudget(1, 12001)).toThrow();
  });
});
