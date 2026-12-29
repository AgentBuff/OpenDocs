import { describe, expect, it } from "vitest";
import type { DocumentModel } from "@open-office/schema/artifact";
import {
  changeLink,
  connections,
  nearestPort,
  route,
  ports,
  anchor,
} from "../src/blocks/shapes/connections.js";
import { buildDuplicateDocumentCommands } from "../src/runtime/documentDuplicate.js";

const link = {
  source: "a",
  target: "b",
  start: "right",
  end: "left",
  line: "elbow",
} as const;
function fixture(split = false) {
  const root = ["a", "b"];
  return {
    root,
    blocks: root.map((id) => ({
      id,
      children: [],
      data: {
        type: "extension",
        data: {
          typeId: "oo.shape",
          raw: {
            groupMembers: root,
            fill: "#f4f4f4",
            ...(id === "a" ? { connections: [link] } : {}),
          },
        },
      },
    })),
    pageSemantics: {
      sections: split ? [{ startBlockId: "b" }] : [],
      footnotes: [],
      endnotes: [],
    },
  } as unknown as DocumentModel;
}
describe("形状连线", () => {
  it("整篇复制重写组合、起点和后续目标，原文档保持不变", () => {
    const original = fixture();
    const commands = buildDuplicateDocumentCommands(
      original,
      null,
      new Map(),
      "doc",
    );
    for (const [i, cmd] of commands.entries())
      expect(cmd.payload).toMatchObject({
        block: {
          id: "doc-b" + i,
          data: {
            data: {
              raw: {
                groupMembers: ["doc-b0", "doc-b1"],
                ...(i === 0
                  ? {
                      connections: [
                        { ...link, source: "doc-b0", target: "doc-b1" },
                      ],
                    }
                  : {}),
              },
            },
          },
        },
      });
    expect(original).toEqual(fixture());
  });
  it("拒绝过期、重复、跨节、自连和越界目标，保留非连线属性", () => {
    const old = [link];
    expect(() => changeLink(fixture(), "a", undefined, link)).toThrow(/已变化/);
    expect(() => changeLink(fixture(), "a", old, link)).toThrow(/已经连接/);
    expect(() => changeLink(fixture(true), "a", old, link)).toThrow(/同一节/);
    for (const target of ["a", "missing"])
      expect(() =>
        changeLink(fixture(), "a", old, { ...link, target }),
      ).toThrow();
    expect(changeLink(fixture(), "a", old, 0)).toEqual({
      type: "setExtensionData",
      blockId: "a",
      data: {
        typeId: "oo.shape",
        raw: { fill: "#f4f4f4", groupMembers: ["a", "b"] },
      },
    });
    expect(
      connections("a", [
        { ...link, source: "c" },
        { ...link, start: "unknown" },
        null,
      ]),
    ).toEqual([]);
    expect(connections("a", Array(33).fill(link))).toEqual([]);
  });
  it("四边端点的所有组合均得到首尾对齐的正交线，超出吸附半径后取消", () => {
    const a = { left: 20, top: 20, width: 100, height: 65 },
      b = { ...a, left: 160, top: 144 };
    expect(nearestPort(a, { x: 45, y: 1 }, 18)).toBeUndefined();
    for (const start of ports)
      for (const end of ports) {
        const points = route(a, b, { ...link, start, end });
        expect(points[0]).toEqual(anchor(a, start));
        expect(points.at(-1)).toEqual(anchor(b, end));
        expect(nearestPort(b, points.at(-1)!, 18)?.port).toBe(end);
        points
          .slice(1)
          .forEach((p, i) =>
            expect(p.x === points[i]!.x || p.y === points[i]!.y).toBe(true),
          );
      }
  });
});
