import type { SpreadsheetPolicy } from "../api.js";

// The render generation is local to the page. Only the policy returned by
// the server belongs in reconnect comparisons and protected draft handoffs.
export type SheetAccess = { policy: SpreadsheetPolicy; generation: number };

export function nextSheetAccess(current: SheetAccess | undefined, policy: SpreadsheetPolicy): SheetAccess {
  if (!current) return { policy, generation: 0 };
  const previous = current.policy;
  if (JSON.stringify(previous) === JSON.stringify(policy)) return current;

  const sameScope = previous.collectionSheetId === policy.collectionSheetId &&
    previous.storageEncrypted === policy.storageEncrypted && previous.cellWriteMode === policy.cellWriteMode &&
    JSON.stringify(previous.rules) === JSON.stringify(policy.rules);
  const columns = policy.privateColumns;
  let keep = false;
  if (sameScope && columns?.length) {
    if (previous.version === policy.version) {
      // First-writer claims change hidden rows without advancing the policy
      // version. The editor checks its own target before the next paint.
      const fixed = (p: SpreadsheetPolicy) => p.privateColumns?.map(({hiddenRows, ...column}) =>
        column.assignedRows ? { ...column, hiddenRows } : column);
      keep = JSON.stringify(fixed(previous)) === JSON.stringify(fixed(policy));
    } else if (policy.version === previous.version + 1) {
      // With a gap, the same final roster may conceal a revoke and regrant.
      const grants = (p: SpreadsheetPolicy) => p.privateColumns?.map(({maskRules: _, ...column}) => column);
      const masks = (p: SpreadsheetPolicy) => p.privateColumns?.map(column => column.maskRules);
      keep = JSON.stringify(grants(previous)) === JSON.stringify(grants(policy)) &&
        (columns.every(column => column.assignedRows !== undefined) ||
          JSON.stringify(masks(previous)) !== JSON.stringify(masks(policy)));
    }
  }
  return { policy, generation: keep ? current.generation : current.generation + 1 };
}
