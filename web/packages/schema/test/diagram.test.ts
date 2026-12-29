import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot } from "../src/artifact.js";

function parse(diagram: unknown, rotation = 0, textInset = 12) {
  const transform = { x: 10, y: 10, width: 300, height: 240, rotation };
  const elements = [
    { id: "paper", typeId: "whiteboard.frame", transform, attrs: { diagram }, children: [] },
    { id: "step", typeId: "whiteboard.shape", transform, attrs: { textInset }, children: [] },
  ];
  return parseSnapshot({
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact",
      schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "board",
      revision: 1,
      kind: "whiteboard",
      payload: { kind: "whiteboard", data: { elements, camera: { x: 0, y: 0, scale: 1 } } },
    },
  });
}
describe("diagram frames", () => {
  const page = { kind: "page", grid: "squares" };
  const pool = { kind: "pool", vertical: true, lanes: ["评审", "实施"] };
  it("preserves page and pool settings", () => {
    for (const diagram of [page, pool])
      expect(parse(diagram)).toMatchObject({
        artifact: { payload: { data: { elements: [{ attrs: { diagram } }, { attrs: { textInset: 12 } }] } } },
      });
  });
  it("rejects mixed settings, unsupported grid, malformed or undersized lanes", () => {
    for (const value of [
      { ...page, vertical: false },
      { ...page, grid: "unknown" },
      { ...pool, lanes: [] },
      { ...pool, lanes: ["  "] },
      { ...pool, lanes: ["一".repeat(49)] },
      { ...pool, lanes: Array(7).fill("审核") },
    ])
      expect(() => parse(value)).toThrow();
    expect(() => parse(page, 90)).toThrow();
    expect(() => parse(page, 0, 65)).toThrow();
  });
});
