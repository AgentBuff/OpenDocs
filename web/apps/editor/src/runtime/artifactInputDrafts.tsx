import { accountStorage } from "../auth/accountStorage.js";
import { createContext, useCallback, useContext, useEffect, useRef, useState, type ReactNode } from "react";

interface InputDraftContextValue { artifactId: string; ownerId: string }
const InputDraftContext = createContext<InputDraftContextValue | null>(null);
export function ArtifactInputDraftProvider({ artifactId, ownerId, children }: InputDraftContextValue & { children: ReactNode }) {
  return <InputDraftContext.Provider value={{ artifactId, ownerId }}>{children}</InputDraftContext.Provider>;
}
interface InputDraft<T> { value: T; baseline: string }

/** Input-only drafts never change the domain snapshot until a semantic command accepts them. */
export function useArtifactInputDraft<T>(key: string, initial: T, validate: (value: unknown) => value is T, explicitContext?: InputDraftContextValue) {
  const inherited = useContext(InputDraftContext);
  const context = explicitContext ?? inherited;
  const storage = accountStorage();
  const storageKey = context ? `open-office:input-draft:v1:${encodeURIComponent(context.artifactId)}:${encodeURIComponent(context.ownerId)}:${encodeURIComponent(key)}` : null;
  const [draft, setDraft] = useState<InputDraft<T> | null>(null);
  const draftRef = useRef<InputDraft<T> | null>(null);
  const draftKeyRef = useRef(storageKey);
  const [warning, setWarning] = useState<string | null>(null);
  const baseline = JSON.stringify(initial);
  useEffect(() => {
    draftKeyRef.current = storageKey; draftRef.current = null; setDraft(null); setWarning(null);
    if (!storageKey) return;
    try {
      const raw = storage.getItem(storageKey);
      if (!raw) return;
      const stored = JSON.parse(raw) as InputDraft<T>;
      if (typeof stored.baseline !== "string" || !validate(stored.value)) throw new Error("invalid draft");
      draftRef.current = stored; setDraft(stored);
    } catch { setWarning("无法读取本机输入草稿，原始记录已保留。"); }
  }, [storageKey]); // The baseline deliberately belongs to the first edit, not later remote updates.
  const update = useCallback((value: T) => {
    const next = { value, baseline: draftKeyRef.current === storageKey ? draftRef.current?.baseline ?? baseline : baseline };
    draftKeyRef.current = storageKey;
    try { if (storageKey) storage.setItem(storageKey, JSON.stringify(next)); }
    catch { setWarning("输入草稿无法保存到本机，请保持页面打开并完成保存。"); }
    draftRef.current = next; setDraft(next);
  }, [storageKey, baseline]);
  const clear = useCallback(() => {
    try { if (storageKey) storage.removeItem(storageKey); }
    catch { setWarning("无法清除本机输入草稿。"); }
    if (draftKeyRef.current === storageKey) { draftRef.current = null; setDraft(null); }
  }, [storageKey]);
  const clearIf = useCallback((value: T) => {
    if (draftKeyRef.current !== storageKey) {
      try {
        const raw = storageKey && storage.getItem(storageKey);
        if (raw && JSON.stringify((JSON.parse(raw) as InputDraft<T>).value) === JSON.stringify(value)) storage.removeItem(storageKey!);
      } catch { setWarning("无法清除本机输入草稿。"); }
      return;
    }
    if (JSON.stringify(draftRef.current?.value) === JSON.stringify(value)) clear();
  }, [clear, storageKey]);
  const acceptRemoteBaseline = useCallback(() => {
    const current = draftRef.current;
    if (!current) return;
    const next = { ...current, baseline };
    try { if (storageKey) storage.setItem(storageKey, JSON.stringify(next)); }
    catch { setWarning("输入草稿无法保存到本机，请保持页面打开并完成保存。"); }
    draftRef.current = next; setDraft(next);
  }, [storageKey, baseline]);
  const currentDraft = draftKeyRef.current === storageKey ? draft : null;
  const conflicted = Boolean(currentDraft && currentDraft.baseline !== baseline && JSON.stringify(currentDraft.value) !== baseline);
  useEffect(() => {
    if (!warning || !currentDraft) return;
    const beforeUnload = (event: BeforeUnloadEvent) => { event.preventDefault(); event.returnValue = ""; };
    window.addEventListener("beforeunload", beforeUnload);
    return () => window.removeEventListener("beforeunload", beforeUnload);
  }, [warning, Boolean(currentDraft)]);
  return { value: currentDraft?.value ?? initial, draft: currentDraft, update, clear, clearIf, conflicted, acceptRemoteBaseline, warning };
}

export function artifactInputDraftKeys(artifactId: string, ownerId: string): string[] {
  const storage = accountStorage();
  const prefix = `open-office:input-draft:v1:${encodeURIComponent(artifactId)}:${encodeURIComponent(ownerId)}:`;
  try {
    const keys: string[] = [];
    for (let i = 0; i < storage.length; i++) {
      const key = storage.key(i);
      if (key?.startsWith(prefix)) keys.push(decodeURIComponent(key.slice(prefix.length)));
    }
    return keys;
  } catch { return []; }
}
