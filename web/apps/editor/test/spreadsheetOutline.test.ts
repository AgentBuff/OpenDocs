import { describe, expect, it } from "vitest";
import type { OutlineGroup } from "@open-office/schema/artifact";
import {
  collectCollapsedOutlineIndices,
  collectCollapsedOutlineRuns,
  computeOutlineLayout,
  hasMatchingOutlineGroup,
  MAX_OUTLINE_DEPTH,
  mergeHiddenRuns,
  outlineLevelForButton,
  validateNewOutlineGroup,
} from "../src/spreadsheet/spreadsheetOutline.js";

describe("spreadsheetOutline 大纲分组辅助函数", () => {
  it("空分组返回零深度与空隐藏集合", () => {
    const layout = computeOutlineLayout([]);
    expect(layout.items).toEqual([]);
    expect(layout.maxDepth).toBe(0);
    expect(layout.levelButtons).toEqual([]);
    expect(layout.hiddenIndices.size).toBe(0);
    expect(layout.hiddenRuns).toEqual([]);
  });

  it("计算嵌套深度、层级按钮、折叠按钮位置与祖先折叠遮蔽", () => {
    const groups: OutlineGroup[] = [
      { start: 1, end: 6, collapsed: false },
      { start: 1, end: 2, collapsed: true },
      { start: 4, end: 5, collapsed: false },
    ];
    const layout = computeOutlineLayout(groups, 20);
    expect(layout.maxDepth).toBe(2);
    expect(layout.levelButtons).toEqual([1, 2, 3]);
    expect(layout.items.map((item) => ({
      span: [item.group.start, item.group.end],
      depth: item.depth,
      lane: item.lane,
      toggle: item.toggleIndex,
      hiddenByAncestor: item.hiddenByAncestor,
    }))).toEqual([
      { span: [1, 6], depth: 1, lane: 0, toggle: 7, hiddenByAncestor: false },
      { span: [1, 2], depth: 2, lane: 1, toggle: 3, hiddenByAncestor: false },
      { span: [4, 5], depth: 2, lane: 1, toggle: 6, hiddenByAncestor: false },
    ]);
    // 展开父级时，已折叠的子分组仍然保持隐藏
    expect([...layout.hiddenIndices]).toEqual([1, 2]);
    expect(layout.hiddenRuns).toEqual([[1, 3]]);

    // 折叠父级后，所有子分组被祖先隐藏且总隐藏集覆盖整个父区间
    const collapsedParent: OutlineGroup[] = [
      { start: 1, end: 6, collapsed: true },
      { start: 1, end: 2, collapsed: false },
      { start: 4, end: 5, collapsed: true },
    ];
    const collapsedLayout = computeOutlineLayout(collapsedParent, 20);
    expect(collapsedLayout.items[0]?.hiddenByAncestor).toBe(false);
    expect(collapsedLayout.items[1]?.hiddenByAncestor).toBe(true);
    expect(collapsedLayout.items[2]?.hiddenByAncestor).toBe(true);
    expect([...collapsedLayout.hiddenIndices]).toEqual([1, 2, 3, 4, 5, 6]);
    expect(collapsedLayout.hiddenRuns).toEqual([[1, 7]]);
  });

  it("位于边界末尾的分组将折叠按钮夹紧在 end 处", () => {
    const layout = computeOutlineLayout([{ start: 0, end: 9, collapsed: false }], 10);
    expect(layout.items[0]?.toggleIndex).toBe(9);
  });

  it("collectCollapsedOutlineIndices 与 mergeHiddenRuns 正确合并相邻与重叠隐藏区间", () => {
    const groups: OutlineGroup[] = [
      { start: 2, end: 3, collapsed: true },
      { start: 4, end: 5, collapsed: true },
      { start: 10, end: 11, collapsed: false },
      { start: 12, end: 13, collapsed: true },
    ];
    expect(collectCollapsedOutlineRuns(groups)).toEqual([[2, 6], [12, 14]]);
    expect([...collectCollapsedOutlineIndices(groups)]).toEqual([2, 3, 4, 5, 12, 13]);
    expect(mergeHiddenRuns([[0, 2], [7, 9]], [[2, 5], [8, 12]])).toEqual([[0, 5], [7, 12]]);
  });

  it("hasMatchingOutlineGroup 与引擎 UngroupAxis 匹配语义一致", () => {
    const groups: OutlineGroup[] = [
      { start: 2, end: 8, collapsed: false },
      { start: 12, end: 15, collapsed: false },
    ];
    expect(hasMatchingOutlineGroup(groups, 2, 8)).toBe(true); // exact
    expect(hasMatchingOutlineGroup(groups, 4, 5)).toBe(true); // enclosed
    expect(hasMatchingOutlineGroup(groups, 10, 16)).toBe(true); // contains group
    expect(hasMatchingOutlineGroup(groups, 9, 11)).toBe(false); // disjoint
    expect(hasMatchingOutlineGroup(groups, 1, 5)).toBe(false); // partial overlap only
    expect(hasMatchingOutlineGroup(groups, 5, 2)).toBe(false); // invalid range
  });

  it("validateNewOutlineGroup 校验越界、部分重叠、幂等重复与 8 级深度上限", () => {
    const existing: OutlineGroup[] = [{ start: 2, end: 6, collapsed: false }];
    expect(validateNewOutlineGroup(existing, 2, 6, 100)).toBeNull(); // idempotent
    expect(validateNewOutlineGroup(existing, 3, 5, 100)).toBeNull(); // strictly nested
    expect(validateNewOutlineGroup(existing, 0, 8, 100)).toBeNull(); // strictly enclosing
    expect(validateNewOutlineGroup(existing, 0, 4, 100)).toContain("部分重叠");
    expect(validateNewOutlineGroup(existing, -1, 2, 100)).toContain("无效");
    expect(validateNewOutlineGroup(existing, 0, 100, 100)).toContain("无效");

    const deep: OutlineGroup[] = Array.from({ length: MAX_OUTLINE_DEPTH }, (_, i) => ({
      start: i,
      end: 20 - i,
      collapsed: false,
    }));
    expect(validateNewOutlineGroup(deep, 8, 12, 100)).toContain("8 级");
  });

  it("outlineLevelForButton 将 1..N+1 按钮映射为引擎 maxExpandedLevel (k - 1)", () => {
    expect(outlineLevelForButton(1)).toBe(0);
    expect(outlineLevelForButton(2)).toBe(1);
    expect(outlineLevelForButton(3)).toBe(2);
    expect(outlineLevelForButton(99)).toBe(MAX_OUTLINE_DEPTH);
  });
});
