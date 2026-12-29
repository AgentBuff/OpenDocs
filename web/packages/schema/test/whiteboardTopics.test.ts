import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type SceneElement, type SnapshotEnvelope } from "../src/artifact.js";

function topic(id: string, children: string[] = []): SceneElement {
  return { id, children, typeId: "whiteboard.topic", attrs: { text: id },
    transform: { x: 100, y: 200, width: 160, height: 48, rotation: 0 } };
}

function snapshot(...elements: SceneElement[]): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION,
    artifactId: "board", revision: 1, kind: "whiteboard", payload: {
      kind: "whiteboard", data: { elements, camera: { x: 0, y: 0, scale: 1 } },
    } } };
}

describe("whiteboard topic trees", () => {
  it("preserves multiple independent roots and sibling order without mapping extension types to topics", () => {
    const original = snapshot(topic("A", ["C", "B"]), topic("B"), topic("C"), topic("D"),
      { ...topic("E"), typeId: "vendor.topic", attrs: { extension: [2, 1] } });
    expect(parseSnapshot(original)).toEqual(original);
  });
  it("rejects missing, shared, cyclic and non-topic child edges", () => {
    const other = { ...topic("B"), typeId: "whiteboard.sticky" };
    for (const bad of [
      snapshot(topic("A", ["B"])), snapshot(topic("A", ["B"]), topic("B", ["A"])),
      snapshot(topic("A", ["C"]), topic("B", ["C"]), topic("C")),
      snapshot(topic("A", ["B"]), other), snapshot(topic("A"), { ...other, children: ["A"] }),
    ]) expect(() => parseSnapshot(bad)).toThrow();
  });
  it("requires textual labels and validates locked state and reserved attributes", () => {
    for (const attrs of [{}, { text: 12 }, { text: "A", locked: "yes" }, { text: "A", parentId: "B" }]) {
      expect(() => parseSnapshot(snapshot({ ...topic("A"), attrs }))).toThrow(/脑图/);
    }
  });
});
