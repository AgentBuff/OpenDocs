import { useId, useState, type ReactNode } from "react";
import type { ConflictChoice, ConflictVersion } from "../runtime/conflictChoice.js";
import "../styles/offline-sync.css";

interface Comparison {
  target: string;
  label: string;
  local: string;
  remote: string;
}

/** The immutable conflict list identifies what was reviewed. A new list invalidates every choice. */
export function ConflictReview<T>({ items, describe, independent, saving, onResolve, documentDraft }: {
  items: readonly T[];
  describe: (item: T, index: number) => Comparison;
  independent?: boolean;
  saving: boolean;
  onResolve: (choice: ConflictChoice) => Promise<void>;
  documentDraft?: ReactNode;
}) {
  const id = useId();
  const [review, setReview] = useState<{ items: readonly T[]; selected: Map<string, ConflictVersion> }>();
  const selection = review?.items === items ? review.selected : new Map<string, ConflictVersion>();
  const list = (
    <div className="offline-sync-panel__list">
      {items.map((item, index) => {
        const comparison = describe(item, index);
        const { target, label } = comparison;
        return (
          <div key={target} className="offline-sync-panel__comparison" role="group" aria-label={label}>
            <strong>{label}</strong>
            {(["local", "remote"] as const).map(version => {
              const title = documentDraft
                ? version === "local" ? "本地未保存内容" : "其他编辑者已保存内容"
                : version === "local" ? "我的修改" : "远端修改";
              return independent ? (
                <label className="oo-notify-card__diff-pane offline-sync-panel__option" key={version}>
                  <b><input type="radio" name={`${id}-${index}`} aria-label={title}
                    checked={selection.get(target) === version} disabled={saving}
                    onChange={() => setReview({ items, selected: new Map(selection).set(target, version) })} />
                    {title}</b>
                  <span>{comparison[version]}</span>
                </label>
              ) : (
                <div className="oo-notify-card__diff-pane" key={version}><b>{title}</b><pre>{comparison[version]}</pre></div>
              );
            })}
          </div>
        );
      })}
    </div>
  );
  return (
    <>
      {documentDraft ? list : (
        <details className="offline-sync-panel__versions">
          <summary>比较本机和远端内容</summary>
          {list}
        </details>
      )}
      <div className="oo-notify-card__actions">
        {selection.size ? (
          <>
            <span role="status">已选择 {selection.size} / {items.length}</span>
            <button type="button" disabled={saving} onClick={() => setReview(undefined)}>清空选择</button>
            <button type="button" className="oo-notify-btn--primary" disabled={saving || selection.size !== items.length}
              onClick={() => { void onResolve(selection); }}>应用所选版本</button>
          </>
        ) : (
          <>
            <button type="button" className="oo-notify-btn--primary" disabled={saving} onClick={() => { void onResolve("local"); }}>
              {documentDraft ? "保存本地版本" : "保留我的修改"}
            </button>
            <button type="button" disabled={saving} onClick={() => { void onResolve("remote"); }}>
              {documentDraft ? "采用远端版本" : "采用远端修改"}
            </button>
          </>
        )}
        {documentDraft}
      </div>
    </>
  );
}
