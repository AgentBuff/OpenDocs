import { describe, expect, it } from "vitest";
import { canPoint, closeFormulaCalls, cycleReference, referenceHighlights, sheetPrefix } from "../src/spreadsheet/formulaReferences.js";

describe("formula references", () => {
  it("finishes only unmatched trailing calls outside literals", () => {
    expect(closeFormulaCalls("=SUM('O''Brien (A)'!A:A")).toBe("=SUM('O''Brien (A)'!A:A)");
    expect(closeFormulaCalls('=IF(TRUE,SUM(2,3')).toBe('=IF(TRUE,SUM(2,3))');
    expect(closeFormulaCalls('=CONCAT("a)""("')).toBe('=CONCAT("a)""(")');
    for (const text of ['=SUM(', '=IF(A1,', '=SUM(1+', '=TEXT("x', '=)SUM(A1', 'SUM(2']) {
      expect(closeFormulaCalls(text)).toBe(text);
    }
  });
  it("toggles full-axis locks and preserves unrelated references", () => {
    const value = '=SUM(A:C,$4:$2,"C:C",XFE:XFE,0:0,1:1048577)';
    const next = cycleReference(value, 1, value.length)!;
    expect(next.value).toBe('=SUM($A:$C,4:2,"C:C",XFE:XFE,0:0,1:1048577)');
    expect(cycleReference(next.value, next.start, next.end)?.value).toBe(value);
  });
  it("marks distinct source ranges including reversed rows and quoted sheet names", () => {
    const value = "=SUM(A1,A1,3:2,'O''Brien A1'!$C:$B,明细!B3:A2,LOG10(21))";
    const here = referenceHighlights(value, { id: "s", name: "Data" }, true);
    expect(here).toHaveLength(2);
    expect(here[0].color).not.toBe(here[1].color);
    expect(here[1].range).toEqual({ startRow: 1, endRow: 2, startColumn: 0, endColumn: 16383 });
    const there = referenceHighlights(value, { id: "t", name: "O'Brien A1" }, false);
    expect(there).toHaveLength(1);
    expect(there[0].range).toEqual({ startRow: 0, endRow: 1048575, startColumn: 1, endColumn: 2 });
    expect(referenceHighlights(value, { id: "t", name: "明细" }, false)[0].range)
      .toEqual({ startRow: 1, endRow: 2, startColumn: 0, endColumn: 1 });
  });
  it("cycles a range together, preserving sheet names and the rest of the expression", () => {
    let value = "=SUM(" + sheetPrefix("O'Brien A2") + "B2:C3,10)";
    let at = value.indexOf(",");
    for (const range of ["$B$2:$C$3", "B$2:C$3", "$B2:$C3", "B2:C3"]) {
      const result = cycleReference(value, at, at)!;
      expect(result.value).toBe("=SUM('O''Brien A2'!" + range + ",10)");
      value = result.value;
      at = value.indexOf(",");
      expect([result.start, result.end]).toEqual([at, at]);
    }
  });
  it("distinguishes selected cells from strings, names, out-of-bounds cells and functions", () => {
    const value = '=LOG10(A1)+A2!B4+"A4""A5"+Q1_data+XFE1+A1048577+XFD1048576';
    const next = cycleReference(value, 1, value.length)!;
    expect(next.value).toBe('=LOG10($A$1)+A2!$B$4+"A4""A5"+Q1_data+XFE1+A1048577+$XFD$1048576');
    expect(next.end).toBe(next.value.length);
    expect(cycleReference("A1", 2, 2)).toBeNull();
    expect(cycleReference("=SUM()", 4, 4)).toBeNull();
  });
  it("only points at operand positions and outside literals", () => {
    expect(canPoint("=SUM(", 5, 5)).toBe(true);
    expect(canPoint('="A1+', 5, 5)).toBe(false);
    expect(canPoint("='O''Brien+", 11, 11)).toBe(false);
    expect(canPoint("=A1", 3, 3)).toBe(false);
    expect(canPoint('="A1+"', 5, 5)).toBe(false);
    expect(canPoint("='A1+'!C1", 5, 5)).toBe(false);
    expect(canPoint('=SUM("a""b",', 12, 12)).toBe(true);
  });
});
