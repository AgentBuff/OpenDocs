// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { measureDocumentPages } from "../src/runtime/documentPagination.js";

// jsdom does not typeset text. Supply physical rectangles in viewport space,
// as a browser would after wrapping text and applying paragraph/table styles.
const origin = 37.5;
function rect(offsets: string) {
  const [start, end] = offsets.split(":").map(Number);
  return new DOMRect(10, origin + start, 210, end - start);
}

beforeEach(() => {
  vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function (this: Element) {
    return rect(this.getAttribute("data-box") ?? "0:0");
  });
  Object.defineProperty(Range.prototype, "getClientRects", {
    configurable: true,
    value(this: Range) {
      const boxes = this.startContainer.parentElement?.getAttribute("data-lines");
      return boxes ? boxes.split(" ").map(rect) : [];
    },
  });
});

afterEach(() => {
  vi.restoreAllMocks();
  Reflect.deleteProperty(Range.prototype, "getClientRects");
});

function edges(markup: string, available: number) {
  const flow = document.createElement("div");
  flow.innerHTML = markup;
  const pages = measureDocumentPages(flow, available);
  let previousEnd = 0;
  for (const page of pages) {
    expect(page.start).toBe(previousEnd);
    expect(page.end - page.start).toBeLessThanOrEqual(available);
    if (pages.length > 1) expect(page.end).toBeGreaterThan(page.start);
    previousEnd = page.end;
  }
  return pages.map(page => page.end);
}

describe("document preview pagination", () => {
  it("uses wrapped text rectangles including overlapping runs and fractional viewport offsets", () => {
    const paragraph = `<p data-box="0:135.25"><b data-lines="0:15 15:29 29:48.25">wrapped</b>
      <span data-lines="31:48.25 48.25:67 67:88.5 88.5:106 106:135.25">mixed runs</span></p>`;
    expect(edges(paragraph, 50)).toEqual([48.25, 88.5, 135.25]);
  });

  it("applies forced breaks before nested blocks and suppresses a break before the first visible content", () => {
    const markup = `<section data-block-id="group" data-box="0:128">
      <p data-page-break-before="true" data-box="9:28" data-lines="9:28">first</p>
      <p style="break-before:page" data-box="45:65" data-lines="45:65">second</p>
      <p data-box="92:128" data-lines="92:108 108:128">third</p></section>`;
    expect(edges(markup, 100)).toEqual([45, 128]);
  });

  it("does not add a blank sheet when natural pagination has already broken in the next block's margin", () => {
    expect(edges(`<p data-box="0:90" data-lines="0:90">content</p>
      <p data-page-break-before="true" data-box="105:130" data-lines="105:130">next</p>`, 100))
      .toEqual([100, 130]);
  });

  it("moves a keep-lines paragraph that fits one sheet and wraps an oversized paragraph at its visible lines", () => {
    expect(edges(`<p data-box="0:25" data-lines="0:25">a</p>
      <p data-keep-lines="true" data-box="25:70" data-lines="25:45 45:70">b</p>
      <p data-keep-lines="true" data-box="70:148" data-lines="70:86 86:101 101:121 121:137 137:148">c</p>`, 55))
      .toEqual([25, 70, 121, 148]);
  });

  it("keeps table rows and merged cells together when they can fit", () => {
    const table = `<table data-box="0:132"><tbody>
      <tr data-box="0:30"><td></td></tr>
      <tr data-box="30:60"><td rowspan="2" data-box="30:90">merged</td></tr>
      <tr data-box="60:90"><td></td></tr>
      <tr data-box="90:132"><td></td></tr></tbody></table>`;
    expect(edges(table, 68)).toEqual([30, 90, 132]);
  });

  it("splits an oversized table row at its inner lines and covers a tall image without gaps", () => {
    expect(edges(`<table data-box="0:140"><tbody><tr data-box="0:140">
      <td data-lines="0:28 28:56 56:84 84:112 112:140">long cell</td></tr></tbody></table>`, 72))
      .toEqual([56, 112, 140]);
    expect(edges('<img data-box="0:421">', 150)).toEqual([150, 300, 421]);
  });

  it("keeps text intact when staggered floating images leave no common boundary", () => {
    expect(edges(`<img data-box="0:65"><img data-box="60:120">
      <p data-box="0:124" data-lines="0:16 16:32 32:48 48:64 64:80 80:96 96:112 112:124">lines</p>`, 70))
      .toEqual([64, 124]);
  });

  it("uses the visible crop frame and caption even when the source image overflows the paper", () => {
    expect(edges(`<figure data-block-id="photo" data-box="0:56">
      <div data-print-image-frame data-box="0:40"><img data-box="-60:240"></div>
      <figcaption data-lines="42:56">caption</figcaption></figure>`, 80)).toEqual([56]);
  });

  it("returns a single empty page for empty sections and respects the height of empty paragraphs", () => {
    expect(edges("", 60)).toEqual([0]);
    expect(edges('<p data-box="0:40"></p><p data-box="40:70" data-page-break-before="true"></p>', 80))
      .toEqual([40, 70]);
    for (const height of [0, NaN, Infinity]) expect(() => edges("", height)).toThrow(RangeError);
  });
});
