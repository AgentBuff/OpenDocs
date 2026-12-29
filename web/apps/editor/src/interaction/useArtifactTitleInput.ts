import { useCallback, useEffect, useRef, useState, type InputHTMLAttributes } from "react";
import { api, ApiRequestError } from "../api.js";
import { commitArtifactTitle, hasPendingArtifactTitleCommits } from "./artifactTitleCommits.js";

/** Serialize renames and preserve a newer input draft while a previous request settles. */
export function useArtifactTitleInput(id: string, title: string, fallback: string, readOnly: boolean,
  onSaved: () => void, onError: (message: string) => void) {
  const [value, setValue] = useState(title || fallback);
  const state = useRef({ confirmed: title, attempt: 0, editing: false, dirty: false });
  const acceptInitialTitle = useCallback((initial: string) => {
    const current = state.current;
    if (current.attempt || current.editing) return;
    current.confirmed = initial;
    setValue(initial || fallback);
  }, [fallback]);
  useEffect(() => acceptInitialTitle(title), [acceptInitialTitle, title]);

  const save = async () => {
    const current = state.current;
    const trimmed = value.trim() || fallback;
    setValue(trimmed);
    if (trimmed === current.confirmed && !hasPendingArtifactTitleCommits(id)) return;
    const attempt = ++current.attempt;
    try {
      const saved = await commitArtifactTitle(id, trimmed, current.confirmed);
      // A newer queued rename may fail, so capture the last server value even then.
      current.confirmed = saved.title;
      if (attempt !== current.attempt) return;
      if (!current.editing) setValue(saved.title);
      onSaved();
    } catch (error) {
      if (attempt !== current.attempt) return;
      if (error instanceof ApiRequestError && [409, 412].includes(error.status)) {
        const latest = await api.getMeta(id).catch(() => null);
        if (attempt !== current.attempt) return;
        if (latest) current.confirmed = latest.title;
      }
      if (!current.editing) setValue(current.confirmed || fallback);
      onError(error instanceof Error ? error.message : "重命名失败");
    }
  };

  const input: InputHTMLAttributes<HTMLInputElement> = {
    value, readOnly,
    onFocus: () => { state.current.editing = true; },
    onChange: event => {
      state.current.dirty = true;
      setValue(event.target.value);
    },
    onBlur: () => {
      const current = state.current;
      current.editing = false;
      if (!readOnly && current.dirty) void save();
      else if (!hasPendingArtifactTitleCommits(id)) setValue(current.confirmed || fallback);
      current.dirty = false;
    },
    onKeyDown: event => {
      if (event.nativeEvent.isComposing || event.keyCode === 229) return;
      if (event.key !== "Enter" && event.key !== "Escape") return;
      if (event.key === "Escape") {
        state.current.dirty = false;
        setValue(state.current.confirmed || fallback);
      }
      event.preventDefault();
      event.currentTarget.blur();
    },
  };
  return { input, value, acceptInitialTitle };
}
