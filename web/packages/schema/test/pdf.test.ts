import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot } from "../src/artifact.js";

const marker = {
  id: "source", typeId: "whiteboard.pdf", attrs: { pages: 2000 }, children: [],
  transform: { x: 0, y: 0, width: 100, height: 100, rotation: 0 },
};
function parse(elements: unknown[]) {
  return parseSnapshot({
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "pdf", revision: 1, kind: "whiteboard",
      payload: { kind: "whiteboard", data: { elements, camera: { x: 0, y: 0, scale: 1 } } },
    },
  });
}
describe("PDF source", () => {
  it("accepts one source without other drawing elements", () => {
    expect(() => parse([marker])).not.toThrow();
    const shape = { ...marker, typeId: "whiteboard.shape", id: "shape" };
    expect(() => parse([shape, marker])).toThrow();
    expect(() => parse([{ ...marker, children: ["shape"] }, shape])).toThrow();
  });
  it.each([0, null, undefined, -1, 2001, 1.01, "1"])("rejects invalid page count %s", pages => {
    expect(() => parse([{ ...marker, attrs: { pages } }])).toThrow();
  });
});
