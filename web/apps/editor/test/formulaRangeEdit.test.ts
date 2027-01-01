import { describe, expect, it } from "vitest";
import { canAppendReference, referenceHighlights } from "../src/spreadsheet/formulaReferences.js";
import { rangeEditor, tokenAt, type Grip } from "../src/spreadsheet/formulaRangeEdit.js";

const sheet = { id: "s", name: "Sheet 1" };
const bounds = { rows: 1000, columns: 26 };
const cell = (row: number, column: number) => ({ row, column });
function edit(text: string, grip: Grip, down = cell(0,0)) {
  const range = referenceHighlights("=" + text, sheet, true)[0].range;
  return rangeEditor(text, range, grip, down, bounds);
}

describe("formula pointer gestures", () => {
  it.each(["=SUM(A1", "=SUM(A1,$C$2:D4", "=IF(B3,SUM('A) B'!$D:$E", "=MAX(5:9", '=SUM("a""(",C1'])(
    "allows an additional argument after %s", value => {
      expect(canAppendReference(value, value.length)).toBe(true);
    });
  it.each(["=A1", "=SUM(A1)+B2", '=CONCAT("A1', "=SUM((B2", "=SUM(A1_name", "=SUM(XFE1", "=SUM(2", "plain A1"])(
    "does not append a comma to %s", value => {
      expect(canAppendReference(value, value.length)).toBe(false);
    });
  it("keeps an existing list separator outside the edited token", () => {
    expect(canAppendReference("=SUM(A1,20)", 7)).toBe(true);
    expect(canAppendReference("=SUM(A1:B3,20)", 7)).toBe(false);
  });
  it("maps the matching occurrence without changing quoted text or a sheet identifier", () => {
    const value = '=SUM("A1",A1,$A1,\'Sheet 1\'!A1)';
    const [local, qualified] = referenceHighlights(value, sheet, true);
    expect(local.tokens.map(t => t.text)).toEqual(["A1", "$A1"]);
    expect(tokenAt(local.tokens, 13, 16)).toEqual({ index: 13, text: "$A1" });
    expect(qualified.tokens[0].index).toBe(value.lastIndexOf("A1"));
  });
  it("clamps a whole move to the sheet edges without changing size or locks", () => {
    const move = edit("$C3:D$5", "left", cell(3,2));
    expect(move(cell(999,25)).text).toBe("$Y998:Z$1000");
    expect(move(cell(0,0)).text).toBe("$A1:B$3");
    expect(move(cell(3,2)).text).toBe("$C3:D$5");
  });
  it("preserves independently reversed axes and endpoint locks", () => {
    expect(edit("$C2:A$5", "top", cell(1,1))(cell(2,2)).text).toBe("$D3:B$6");
    expect(edit("C$5:$A2", "se")(cell(5,4)).text).toBe("E$6:$A2");
    expect(edit("$A$1", "se")(cell(1,1)).text).toBe("$A$1:$B$2");
    expect(edit("$C1:A$2", "se")(cell(0,0)).text).toBe("$A1:A$1");
  });
  it("resizes from each opposite corner, including dragging beyond it", () => {
    expect(edit("B2:D4", "nw")(cell(5,5)).text).toBe("D4:F6");
    expect(edit("B2:D4", "se")(cell(0,0)).text).toBe("A1:B2");
    expect(edit("B2:D4", "ne")(cell(0,4)).text).toBe("B1:E4");
    expect(edit("B2:D4", "sw")(cell(4,0)).text).toBe("A2:D5");
  });
  it("keeps full axes symbolic and uses their complete bounds for permission checks", () => {
    const columns = edit("$A:C","ne")(cell(3,5));
    expect(columns.text).toBe("$A:F");
    expect(columns.range).toEqual({startRow:0,endRow:1048575,startColumn:0,endColumn:5});
    const rows = edit("4:$2","top",cell(1,1))(cell(3,6));
    expect(rows.text).toBe("6:$4");
    expect(rows.range).toEqual({startRow:3,endRow:5,startColumn:0,endColumn:16383});
  });
});
