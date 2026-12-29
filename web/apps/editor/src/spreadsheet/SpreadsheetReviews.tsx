import type { CellReview } from "./SpreadsheetReviewPreview.js";
import { useMemo } from "react";
import { cellRef } from "@open-office/spreadsheet-ui";
import { api, type SpreadsheetPolicy } from "../api.js";
import { ReviewPanel, useReviews } from "../reviews/ReviewPanel.js";
import { cellAccess, privateColumn } from "./SpreadsheetProtection.js";

export type ReviewCell = { sheetId: string; row: number; column: number };
const source = { title: "表格批注", list: api.spreadsheetReviews, create: api.createSpreadsheetReview };

export function useSpreadsheetReviews(id: string, sheetId: string | null, writable: boolean, readerAccessChange?: () => void) {
  const reviews = useReviews<ReviewCell>(source, id, writable, readerAccessChange, !readerAccessChange);
  const markers = useMemo(() => {
    const result = new Map<string, CellReview[]>();
    for (const t of reviews.page?.threads ?? []) {
      if (t.anchor.sheetId === sheetId && t.state === "open") {
        const key = `${t.anchor.row}:${t.anchor.column}`;
        const group = result.get(key) ?? [];
        const first = t.messages[0], last = t.messages.at(-1);
        if (!first) continue;
        group.push({ id: t.threadId, author: first.authorId, text: first.body, replies: t.messages.length - 1,
          latest: last && last !== first ? { author: last.authorId, text: last.body } : undefined });
        result.set(key, group);
      }
    }
    for (const group of result.values()) group.reverse();
    return result;
  }, [reviews.page, sheetId]);
  return { ...reviews, markers };
}

export function SpreadsheetReviews({ reviews, sheets, policy, revision, synced, start, locate }: {
  reviews: ReturnType<typeof useSpreadsheetReviews>;
  sheets: readonly { id: string; name: string }[];
  policy?: SpreadsheetPolicy;
  revision: number;
  synced: boolean;
  start?: () => void;
  locate: (cell: ReviewCell) => void;
}) {
  return <ReviewPanel<ReviewCell> {...{ reviews, revision, synced, start, locate }}
    address={p => `${sheets.find(s => s.id === p.sheetId)?.name ?? "工作表已移除"} · ${cellRef(p.row, p.column)}`}
    editable={p => sheets.some(s => s.id === p.sheetId) && !privateColumn(policy, p.sheetId, p.column) && cellAccess(policy, p.sheetId, p.row, p.column) === "edit"} />;
}
