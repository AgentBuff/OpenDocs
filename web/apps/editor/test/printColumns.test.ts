// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { columnFragments } from "../src/runtime/printColumnFragments.js";
import { protectedPrefix } from "../src/runtime/printColumnBreaks.js";
import { paginateColumns } from "../src/runtime/printColumns.js";

afterEach(() => {
  document.body.replaceChildren();
  vi.restoreAllMocks();
  Reflect.deleteProperty(Range.prototype, "getClientRects");
});

describe("column fragment boundaries", () => {
  it("retains inline ancestors across cuts and never separates a grapheme across styled runs", () => {
    const source = document.createElement("p");
    source.style.cssText = "padding: 8px 0 12px; text-indent: 2em";
    source.innerHTML = '<a href="#spot"><b>一👩</b><em>‍💻e</em><u>́二<br>三</u></a>';
    const parts = columnFragments(source)!;
    expect(parts.length).toBe(6);
    const emoji = parts.copy(1, 2);
    expect(emoji.textContent).toBe("👩‍💻");
    expect(emoji.querySelector("a b")?.textContent).toBe("👩");
    expect(emoji.querySelector("a em")?.textContent).toBe("‍💻");
    expect(parts.copy(2, 3).textContent).toBe("é");
    expect(parts.copy(4, 5).querySelector('a[href="#spot"] u br')).not.toBeNull();
    const head = parts.copy(0, 3);
    const tail = parts.copy(3, 6);
    expect(head.style.textIndent).toBe("2em");
    expect(head.style.paddingBottom).toBe("0px");
    expect(tail.style.paddingBottom).toBe("12px");
    expect(tail.style.paddingTop).toBe("0px");
    expect(tail.style.textIndent).toMatch(/^0/);
    expect(head.textContent! + tail.textContent!).toBe(source.textContent);
  });

  it("prefers word and punctuation boundaries without stalling on an unbroken word", () => {
    const source = document.createElement("p");
    source.textContent = "页面 agentbuff 文档，排版";
    const parts = columnFragments(source)!;
    expect(parts.breakAt(0, 6)).toBe(3);
    expect(parts.breakAt(3, 6)).toBe(6);
    expect(parts.breakAt(0, 15)).toBe(14);
  });

  it("joins intersecting row spans and preserves captions only at the table start", () => {
    const table = document.createElement("table");
    table.innerHTML = "<caption>项目</caption><colgroup><col><col></colgroup>" +
      "<tr><td rowspan=2>A</td><td>B</td></tr><tr><td rowspan=2>C</td></tr>" +
      "<tr><td>D</td></tr><tr><td>E</td><td>F</td></tr>";
    const parts = columnFragments(table)!;
    expect(parts.length).toBe(2);
    const first = parts.copy(0, 1);
    expect(first.querySelectorAll("tr")).toHaveLength(3);
    expect(first.textContent).toBe("项目ABCD");
    const second = parts.copy(1, 2);
    expect(second.querySelectorAll("col")).toHaveLength(2);
    expect(second.textContent).toBe("EF");
  });

  it("backs up by actual rows to avoid stranding a line in a wider column", () => {
    // Eight characters fit four rows here. The same eight characters
    // would fit in just two rows after the column width doubles.
    const current = document.createElement("div");
    const next = document.createElement("div");
    Object.defineProperty(Range.prototype, "getClientRects", {
      configurable: true,
      value(this: Range) {
        const perRow = this.startContainer.parentElement?.parentElement === current ? 2 : 4;
        return Array.from({ length: Math.ceil(this.toString().length / perRow) },
          (_, row) => new DOMRect(0, row * 20, 28, 18));
      },
    });
    const p = document.createElement("p");
    p.dataset.widowControl = "true";
    p.textContent = "甲乙丙丁戊己庚辛壬癸";
    const parts = columnFragments(p)!;
    const prefix = protectedPrefix(current, next, parts, 0, { node: parts.copy(0, 8), end: 8 });
    expect(prefix?.node.textContent).toBe("甲乙丙丁");
    expect(prefix?.end).toBe(4);
    // With only three rows in this continuation the entire piece must move.
    expect(protectedPrefix(current, next, parts, 4, { node: parts.copy(4, 8), end: 8 })).toBeNull();
    expect(current.childElementCount + next.childElementCount).toBe(0);
  });

  it("keeps a final line intact when only its paragraph gap exceeds a balanced column", () => {
    const flow = document.body.appendChild(document.createElement("div"));
    flow.innerHTML = '<h1 style="padding:4px 0">附录</h1><p data-page-break-before="true" style="padding-bottom:4px">甲乙丙丁</p>';
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function (this: HTMLElement) {
      const lines = Math.ceil((this.textContent?.length ?? 0) / 2);
      const height = this.matches("p,h1") ? lines * 20 + (parseFloat(this.style.paddingTop) || 0) + (parseFloat(this.style.paddingBottom) || 0) : 0;
      return new DOMRect(0, 0, 32, height);
    });
    const pages = paginateColumns(flow, "left", 100);
    expect([...pages[0].querySelectorAll("h1")].map(el => el.textContent)).toEqual(["附录"]);
    expect([...pages[1].querySelectorAll("p")].map(el => el.textContent)).toEqual(["甲乙", "丙丁"]);
  });

  it("paginates in reading order, leaves source DOM intact and cleans up measurement probes", () => {
    const flow = document.body.appendChild(document.createElement("div"));
    flow.innerHTML = '<p data-page-break-before="true">abcdefghij</p><p data-page-break-before="true">1234</p>';
    const original = flow.innerHTML;
    vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function (this: Element) {
      const capacity = this.parentElement?.previousElementSibling ? 2 : 1;
      const height = this.tagName === "P" ? Math.ceil((this.textContent?.length ?? 0) / capacity) * 10 : 0;
      return new DOMRect(0, 0, capacity * 8, height);
    });
    const pages = paginateColumns(flow, "left", 20);
    expect(pages.map(page => page.textContent)).toEqual(["abcdef", "ghij", "1234"]);
    expect(pages[0].querySelector("p")?.textContent).toBe("ab");
    expect(document.body.childElementCount).toBe(1);
    expect(flow.innerHTML).toBe(original);
    expect(paginateColumns(flow, "left", 20).map(page => page.innerHTML)).toEqual(pages.map(page => page.innerHTML));
  });
});
