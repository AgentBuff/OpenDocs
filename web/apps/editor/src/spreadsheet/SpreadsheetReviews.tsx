import type { CellReview } from "./SpreadsheetReviewPreview.js";
import { useSheetMentions } from "./sheetMentions.js";
import { useMemo, useRef } from "react";
import { cellRef } from "@open-office/spreadsheet-ui";
import { api, type SpreadsheetPolicy } from "../api.js";
import { ReviewPanel, useReviews } from "../reviews/ReviewPanel.js";
import { cellAccess, privateColumn } from "./SpreadsheetProtection.js";

export type ReviewCell = { sheetId: string; row: number; column: number };
const source = { title: "表格批注", followMoves: true, list: api.spreadsheetReviews, create: api.createSpreadsheetReview };

export function useSpreadsheetReviews(id: string, sheetId: string | null, revision: number, writable: boolean, readerAccessChange?: () => void, synced = true) {
  const reviews = useReviews<ReviewCell>(source, id, writable, readerAccessChange, !readerAccessChange, synced ? revision : undefined);
  const current = reviews.page?.revision === revision;
  const markers = useMemo(() => {
    const result = new Map<string, CellReview[]>();
    if (!current) return result;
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
  }, [reviews.page, sheetId, current]);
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
  const stale = !!reviews.page?.threads.length && reviews.page.revision !== revision;
  const visible = stale ? {...reviews, page: null, thread: undefined} : reviews;
  return <ReviewPanel<ReviewCell> reviews={visible} synced={synced && !stale} {...{ revision, start, locate }}
    renderComposer={props => <CellComment key={reviews.thread?.threadId ?? JSON.stringify(props.target)} id={reviews.id} {...props} />}
    address={p => `${sheets.find(s => s.id === p.sheetId)?.name ?? "工作表已移除"} · ${cellRef(p.row, p.column)}`}
    editable={p => sheets.some(s => s.id === p.sheetId) && !privateColumn(policy, p.sheetId, p.column) && cellAccess(policy, p.sheetId, p.row, p.column) === "edit"} />;
}

function CellComment({ id,target,creating,draft,edit,busy }: {
  id:string; target:ReviewCell; creating:boolean; draft:string; edit(value:string):void; busy:boolean;
}) {
  const field=useRef<HTMLTextAreaElement>(null);
  const mentions=useSheetMentions({id,point:busy?undefined:target,field,text:draft,change:edit,cell:false});
  return <>
    <textarea ref={field} autoFocus rows={3} disabled={busy} value={draft} aria-autocomplete="list"
      aria-label={creating ? "批注内容" : "回复内容"} placeholder={creating ? "添加批注，可 @协作者" : "回复这条批注，可 @协作者"}
      onChange={e=>edit(e.target.value)} onKeyDown={e=>{
        if (mentions.keyDown(e) || e.nativeEvent.isComposing || e.nativeEvent.keyCode===229) return;
        if (e.key==="Enter" && (e.ctrlKey || e.metaKey)) {
          e.preventDefault();
          e.currentTarget.form?.requestSubmit();
        }
      }} />
    {mentions.popup}
  </>;
}
