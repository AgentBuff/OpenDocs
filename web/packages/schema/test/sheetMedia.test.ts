import { expect, it } from "vitest";
import { parseSpreadsheetModel } from "../src/artifact.js";

const image = {
  id: "picture-1", relationship: "cellImage", target: "file_1", contentType: "image/png",
  anchor: { startRow: 0, startColumn: 1, endRow: 0, endColumn: 1 },
};
const parse = (media: unknown[]) => parseSpreadsheetModel({
  metadata: {}, sheets: [{ id: "s", name: "门店", cells: [], metadata: { media } }],
});
it("validates worksheet media identity, placement and attachment targets at the network boundary", () => {
  const floating = { ...image, id: "m2", relationship: "floatingImage", anchor: { ...image.anchor, endRow: 5 } };
  const file = { ...image, id: "m3", relationship: "attachment", contentType: "text/plain" };
  expect(parse([image, floating]).sheets[0].metadata.media).toEqual([image, floating]);
  expect(parse([file]).sheets[0].metadata.media).toEqual([file]);
  expect(() => parseSpreadsheetModel({ metadata: {}, sheets: [{ id: "s", name: "门店", cells: [],
    metadata: { media: [image], mergedRanges: [{ ...image.anchor, startColumn: 0 }] } }] })).toThrow(/合并区域/);
  for (const bad of [[image, image], [image, file], [{ ...image, target: "../x" }], [{ ...image, contentType: "text/html" }],
    [{ ...image, relationship: "web" }], [{ ...file, anchor: floating.anchor }],
    [{ ...floating, anchor: { ...floating.anchor, endRow: 1048576 } }]]) {
    expect(() => parse(bad)).toThrow();
  }
});
