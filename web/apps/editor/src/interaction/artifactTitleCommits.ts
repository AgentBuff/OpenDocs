import { accountStorage } from "../auth/accountStorage.js";
import { api } from "../api.js";

// Keep request ordering across Editor unmounts within this browser tab. The
// queue holds only pending network work, and releases each artifact when idle.
const pendingTitles = new Map<string, ReturnType<typeof api.patch>>();

export function commitArtifactTitle(id: string, title: string, expectedTitle: string) {
  const account = accountStorage();
  const previous = pendingTitles.get(id);
  const result = (previous?.catch(() => null) ?? Promise.resolve(null)).then(meta => {
    if (account !== accountStorage()) throw new Error("登录账号已更改，请重新打开文件。");
    return api.patch(id, { title, expectedTitle: meta?.title ?? expectedTitle });
  });
  const settled = result.then(() => undefined, () => undefined);
  pendingTitles.set(id, result);
  void settled.then(() => {
    if (pendingTitles.get(id) === result) pendingTitles.delete(id);
  });
  return result;
}

export function waitForArtifactTitleCommits(id: string): Promise<void> {
  return pendingTitles.get(id)?.then(() => undefined, () => undefined) ?? Promise.resolve();
}

export interface ArtifactTitleDraft { title: string; baseline: string }
export interface ArtifactTitleDraftStore {
  read(): ArtifactTitleDraft | null;
  write(draft: ArtifactTitleDraft): void;
  acknowledge(title: string): void;
  clear(): void;
  release(): void;
}
const prefixFor = (id: string) => `open-office:title-draft:v1:${encodeURIComponent(id)}:`;
/** A draft owns a browser lease. A new tab may recover a closed editor without taking a live tab's title. */
export async function openArtifactTitleDraft(id: string): Promise<ArtifactTitleDraftStore> {
  const storage = accountStorage();
  const ownerKey = "open-office:title-owner:v1";
  let owner = sessionStorage.getItem(ownerKey) ?? crypto.randomUUID();
  const prefix = prefixFor(id);
  let release = () => {};
  const claim = async (candidate: string) => {
    if (!navigator.locks) { owner = candidate; return true; }
    return new Promise<boolean>((resolve, reject) => {
      void navigator.locks.request(`${prefix}${candidate}`, { ifAvailable: true }, async lock => {
        if (!lock) { resolve(false); return; }
        owner = candidate;
        const held = new Promise<void>(done => { release = done; }); resolve(true); await held;
      }).catch(reject);
    });
  };
  let claimed = storage.getItem(`${prefix}${encodeURIComponent(owner)}`) !== null && await claim(owner);
  if (!claimed) for (let index = 0; index < storage.length; index++) {
    const key = storage.key(index);
    if (key?.startsWith(prefix) && await claim(decodeURIComponent(key.slice(prefix.length)))) { claimed = true; break; }
  }
  if (!claimed && !await claim(owner)) await claim(crypto.randomUUID());
  sessionStorage.setItem(ownerKey, owner);
  const key = `${prefix}${encodeURIComponent(owner)}`;
  const read = () => {
    const raw = storage.getItem(key); if (!raw) return null;
    const value = JSON.parse(raw) as ArtifactTitleDraft;
    if (typeof value.title !== "string" || typeof value.baseline !== "string") throw new Error("标题恢复记录无效，原始草稿已保留。");
    return value;
  };
  return {
    read,
    write: draft => storage.setItem(key, JSON.stringify(draft)),
    acknowledge: title => {
      const draft = read(); if (!draft) return;
      if (draft.title.trim() === title) storage.removeItem(key);
      else storage.setItem(key, JSON.stringify({ ...draft, baseline: title }));
    },
    clear: () => storage.removeItem(key), release,
  };
}

export function hasPendingArtifactTitleCommits(id: string): boolean {
  return pendingTitles.has(id);
}

/** Recover after missed online events; the caller decides whether a failure is retryable. */
export function retryArtifactTitleDraft(attempt: () => Promise<boolean>): () => void {
  let stopped = false;
  let delay = 1_000;
  let timer: ReturnType<typeof setTimeout>;
  const run = async () => {
    // Unexpected programming errors must not create an unbounded background retry loop.
    const complete = await attempt().catch(() => true);
    if (!stopped && !complete) {
      delay = Math.min(delay * 2, 30_000);
      timer = setTimeout(() => { void run(); }, delay);
    }
  };
  timer = setTimeout(() => { void run(); }, delay);
  return () => { stopped = true; clearTimeout(timer); };
}
