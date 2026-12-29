import { describe, expect, it } from "vitest";
import { columnGroups, watermarkBackground } from "../src/runtime/pageAppearance.js";

describe("page appearance", () => {
  it("keeps all editable roots in document order, including short sections", () => {
    for (const layout of ["left", "right", "two", "three", "single"] as const) {
      for (let n = 0; n <= 20; n++) {
        const roots = Array.from({ length: n }, (_, i) => String(i));
        const groups = columnGroups(roots, layout);
        expect(groups.flat()).toEqual(roots);
        expect(groups.filter(g => g.length)).toHaveLength(Math.min(n, groups.length));
      }
    }
    expect(columnGroups([1, 2, 3], "left")).toEqual([[1], [2, 3]]);
    expect(columnGroups([1, 2, 3], "right")).toEqual([[1, 2], [3]]);
  });

  it("escapes user text in the repeated SVG and keeps the chosen color and opacity", () => {
    const mark = { density: "dense" as const, color: "#168053", opacity: 0.14, text: '内审 <甲> & "乙"' };
    const image = decodeURIComponent(watermarkBackground(mark));
    expect(image).toContain("内审 &lt;甲&gt; &amp; &quot;乙&quot;");
    expect(image).toContain('fill="#168053" fill-opacity="0.14"');
    expect(image).toContain('width="210"');
  });
});
