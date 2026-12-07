import { describe, expect, it } from "vitest";
import { CURRENT_SCHEMA_VERSION, parseSnapshot, type ArtifactKind } from "@open-office/schema/artifact";
import deck from "../../../../fixtures/presentation/v5/minimal-deck.json";
import { artifactCommandScopes } from "../src/runtime/offlineArtifactScopes.js";
import { projectOfflinePresentation } from "../src/presentation/projectOfflinePresentation.js";

const snapshot = (kind: ArtifactKind, data: unknown) => parseSnapshot({ protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "a", revision: 4, kind, payload: { kind, data } } });
const command = (type: string, extra = {}) => ({ typeId: `test.${type}`, payload: { type, ...extra } });
const element = (id: string, text: string) => ({ id, typeId: "whiteboard.text", transform: { x: 0, y: 0, width: 100, height: 100, rotation: 0 }, attrs: { text }, children: [] });

describe("artifact conflict witnesses", () => {
  it("separates whiteboard objects but treats structural edits conservatively", () => {
    const first = snapshot("whiteboard", { elements: [element("a", "A"), element("b", "B")], camera: { x: 0, y: 0, scale: 1 } });
    const remote = snapshot("whiteboard", { elements: [element("a", "A"), element("b", "remote")], camera: { x: 0, y: 0, scale: 1 } });
    expect(artifactCommandScopes(first, [command("updateElement", { elementId: "a" })])).toEqual(artifactCommandScopes(remote, [command("updateElement", { elementId: "a" })]));
    expect(artifactCommandScopes(first, [command("updateElement", { elementId: "b" })])).not.toEqual(artifactCommandScopes(remote, [command("updateElement", { elementId: "b" })]));
    expect(artifactCommandScopes(first, [command("deleteElement", { elementId: "a" })])).not.toEqual(artifactCommandScopes(remote, [command("deleteElement", { elementId: "a" })]));
  });
  it("uses the requested slide when node IDs are reused by another slide", () => {
    const data = structuredClone(deck); data.slides.push({ ...structuredClone(data.slides[0]!), id: "slide-2", orderKey: "00000001" });
    const first = snapshot("presentation", data);
    data.slides[1]!.nodes[0]!.transform.x += 100;
    const remote = snapshot("presentation", data);
    const local = [command("setTextContent", { slideId: "slide-2", nodeId: "title-1" })];
    expect(artifactCommandScopes(first, local)).not.toEqual(artifactCommandScopes(remote, local));
    expect(artifactCommandScopes(first, [command("setTextContent", { slideId: "slide-1", nodeId: "title-1" })])).toEqual(artifactCommandScopes(remote, [command("setTextContent", { slideId: "slide-1", nodeId: "title-1" })]));
  });
  it("keeps complete deck projections read-only, ordered, and at one snapshot revision", () => {
    const data = structuredClone(deck); data.slides.unshift({ ...structuredClone(data.slides[0]!), id: "slide-2", orderKey: "00000001" });
    const source = snapshot("presentation", data), before = JSON.stringify(source);
    const projected = projectOfflinePresentation(source, { canUndo: true, canRedo: false }, undefined, "slide-2");
    expect(projected.slides.map(slide => slide.slideId)).toEqual(["slide-1", "slide-2"]);
    expect(projected.activeSlide?.slideId).toBe("slide-2"); expect(projected.revision).toBe(4);
    expect(projected.activeSlide?.nodes).toHaveLength(2); expect(JSON.stringify(source)).toBe(before);
  });
});
