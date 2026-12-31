import type { OutlineGroup } from "@open-office/schema/artifact";

/** Maximum outline nesting depth enforced by `oo-schema` and `oo-spreadsheet`. */
export const MAX_OUTLINE_DEPTH = 8;

export interface OutlineBracketItem {
  group: OutlineGroup;
  /** 1-based nesting depth (1 = outermost, up to 8 = innermost). */
  depth: number;
  /** 0-based track lane index for gutter layout (`depth - 1`). */
  lane: number;
  /** Axis index where the `[-]` / `[+]` toggle sits (`end + 1`, clamped to `end` at sheet edge). */
  toggleIndex: number;
  /** True when an enclosing ancestor group is collapsed, so this child's toggle is hidden. */
  hiddenByAncestor: boolean;
  /** Whether this group itself is collapsed. */
  collapsed: boolean;
}

export interface OutlineLayout {
  items: OutlineBracketItem[];
  /** Maximum nesting depth across all groups (`0` when there are no groups). */
  maxDepth: number;
  /** Level buttons to render in the gutter corner: `[1, 2, ..., maxDepth + 1]`, or `[]` when empty. */
  levelButtons: number[];
  /** Set of all row/column indices hidden by at least one collapsed group. */
  hiddenIndices: Set<number>;
  /** Sorted disjoint half-open `[start, end)` runs of collapsed indices (composable with `FilteredRows`). */
  hiddenRuns: [number, number][];
}

function strictlyContains(outer: OutlineGroup, inner: OutlineGroup): boolean {
  return outer.start <= inner.start
    && inner.end <= outer.end
    && (outer.start !== inner.start || outer.end !== inner.end);
}

/**
 * Returns sorted, disjoint half-open `[start, end)` runs covering every row or
 * column hidden by at least one collapsed outline group.
 */
export function collectCollapsedOutlineRuns(
  groups: readonly OutlineGroup[] | undefined,
): [number, number][] {
  if (!groups?.length) return [];
  const raw: [number, number][] = [];
  for (const g of groups) {
    if (g.collapsed && g.start <= g.end) {
      raw.push([g.start, g.end + 1]);
    }
  }
  if (!raw.length) return [];
  raw.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const merged: [number, number][] = [raw[0]!];
  for (let i = 1; i < raw.length; i += 1) {
    const [start, end] = raw[i]!;
    const last = merged[merged.length - 1]!;
    if (start <= last[1]) {
      last[1] = Math.max(last[1], end);
    } else {
      merged.push([start, end]);
    }
  }
  return merged;
}

/**
 * Merges two sets of half-open `[start, end)` hidden runs into sorted disjoint
 * runs (for combining `FilteredRows` with collapsed row outline groups).
 */
export function mergeHiddenRuns(
  a: readonly [number, number][],
  b: readonly [number, number][],
): [number, number][] {
  if (!a.length && !b.length) return [];
  const combined: [number, number][] = [...a.map(([s, e]): [number, number] => [s, e]), ...b.map(([s, e]): [number, number] => [s, e])];
  combined.sort((x, y) => x[0] - y[0] || x[1] - y[1]);
  const merged: [number, number][] = [combined[0]!];
  for (let i = 1; i < combined.length; i += 1) {
    const [start, end] = combined[i]!;
    const last = merged[merged.length - 1]!;
    if (start <= last[1]) {
      last[1] = Math.max(last[1], end);
    } else {
      merged.push([start, end]);
    }
  }
  return merged;
}

/**
 * Returns the set of all 0-based row or column indices hidden because they fall
 * inside at least one `collapsed: true` outline group. Uncollapsing a parent
 * group naturally keeps nested collapsed child groups hidden.
 */
export function collectCollapsedOutlineIndices(
  groups: readonly OutlineGroup[] | undefined,
): Set<number> {
  const hidden = new Set<number>();
  const runs = collectCollapsedOutlineRuns(groups);
  for (const [start, end] of runs) {
    for (let i = start; i < end; i += 1) {
      hidden.add(i);
    }
  }
  return hidden;
}

/**
 * Computes full gutter layout metadata for row or column outline groups:
 * 1-based nesting depths (`1..8`), max depth, corner level buttons (`1..N+1`),
 * toggle anchor positions (`end + 1`, clamped at `axisLimit`), and hidden sets.
 */
export function computeOutlineLayout(
  groups: readonly OutlineGroup[] | undefined,
  axisLimit?: number,
): OutlineLayout {
  if (!groups?.length) {
    return {
      items: [],
      maxDepth: 0,
      levelButtons: [],
      hiddenIndices: new Set<number>(),
      hiddenRuns: [],
    };
  }

  let maxDepth = 0;
  const items: OutlineBracketItem[] = groups.map((group) => {
    let depth = 1;
    let hiddenByAncestor = false;
    for (const other of groups) {
      if (strictlyContains(other, group)) {
        depth += 1;
        if (other.collapsed) hiddenByAncestor = true;
      }
    }
    depth = Math.min(MAX_OUTLINE_DEPTH, depth);
    if (depth > maxDepth) maxDepth = depth;
    const toggleIndex = axisLimit !== undefined && group.end + 1 >= axisLimit
      ? group.end
      : group.end + 1;
    return {
      group,
      depth,
      lane: depth - 1,
      toggleIndex,
      hiddenByAncestor,
      collapsed: Boolean(group.collapsed),
    };
  });

  items.sort((a, b) => a.depth - b.depth || a.group.start - b.group.start || b.group.end - a.group.end);
  const levelButtons = Array.from({ length: maxDepth + 1 }, (_, index) => index + 1);
  const hiddenRuns = collectCollapsedOutlineRuns(groups);
  const hiddenIndices = new Set<number>();
  for (const [start, end] of hiddenRuns) {
    for (let i = start; i < end; i += 1) {
      hiddenIndices.add(i);
    }
  }

  return { items, maxDepth, levelButtons, hiddenIndices, hiddenRuns };
}

/**
 * Mirrors `oo-spreadsheet`'s `UngroupAxis` lookup: returns `true` when
 * ungrouping `[start, end]` will remove at least one group (exact match,
 * innermost enclosing group, or contained group(s)).
 */
export function hasMatchingOutlineGroup(
  groups: readonly OutlineGroup[] | undefined,
  start: number,
  end: number,
): boolean {
  if (!groups?.length || start > end) return false;
  return groups.some(
    (g) => (g.start === start && g.end === end)
      || (g.start <= start && end <= g.end)
      || (start <= g.start && g.end <= end),
  );
}

/**
 * Pre-validates adding an outline group `[start, end]` against `oo-schema`
 * invariants (bounds, no partial overlap, nesting depth <= 8). Returns an
 * actionable Chinese error message, or `null` if valid / idempotent no-op.
 */
export function validateNewOutlineGroup(
  groups: readonly OutlineGroup[] | undefined,
  start: number,
  end: number,
  axisLimit: number,
  axisLabel = "行",
): string | null {
  if (start < 0 || start > end || end >= axisLimit) {
    return `${axisLabel}分组范围无效。`;
  }
  const existing = groups ?? [];
  if (existing.some((g) => g.start === start && g.end === end)) {
    return null;
  }
  const candidate: OutlineGroup = { start, end, collapsed: false };
  const combined = [...existing, candidate];
  for (let i = 0; i < combined.length; i += 1) {
    const a = combined[i]!;
    let depth = 1;
    for (let j = 0; j < combined.length; j += 1) {
      if (i === j) continue;
      const b = combined[j]!;
      const disjoint = a.end < b.start || b.end < a.start;
      if (disjoint) continue;
      const bContainsA = b.start <= a.start && a.end <= b.end;
      const aContainsB = a.start <= b.start && b.end <= a.end;
      if (!bContainsA && !aContainsB) {
        return `${axisLabel}分组不能与已有分组部分重叠。`;
      }
      if (bContainsA) depth += 1;
    }
    if (depth > MAX_OUTLINE_DEPTH) {
      return `${axisLabel}分组嵌套层级不能超过 ${MAX_OUTLINE_DEPTH} 级。`;
    }
  }
  return null;
}

/**
 * Maps a 1-based gutter level button `k` (`1..=N+1`) to `maxExpandedLevel` for
 * `setOutlineLevelCommand(sheetId, axis, maxExpandedLevel)` (`k - 1`).
 */
export function outlineLevelForButton(levelButton: number): number {
  return Math.max(0, Math.min(MAX_OUTLINE_DEPTH, Math.floor(levelButton) - 1));
}
