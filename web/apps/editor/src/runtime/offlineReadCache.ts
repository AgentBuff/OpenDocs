import { isDirectoryExpiry } from "./directoryAccess.js";

/** Cache only validated read DTOs. Transactions and authoritative snapshots never use this fallback. */
const PREFIX = "open-office:offline-read:v1:";
function storage(): Storage | null { try { return typeof localStorage === "undefined" ? null : localStorage; } catch { return null; } }
export function cacheRead(key: string, value: unknown): void { try { storage()?.setItem(PREFIX + key, JSON.stringify(value)); } catch { /* Online reads still work if the browser storage is full. */ } }
export function forgetCachedRead(key: string): void { try { storage()?.removeItem(PREFIX + key); } catch { /* Storage can be unavailable. */ } }
export async function cachedRead<T>(key: string, read: () => Promise<T>, parse: (value: unknown) => T): Promise<T> {
  try { const value = await read(); cacheRead(key, value); return value; }
  catch (reason) {
    const status = reason && typeof reason === "object" && "status" in reason ? Number(reason.status) : null;
    if (isDirectoryExpiry(reason) || status === 401 || status === 403 || status === 404) { forgetCachedRead(key); throw reason; }
    const disconnected = typeof navigator !== "undefined" && !navigator.onLine;
    const transient = status !== null ? status >= 500 : disconnected || reason instanceof TypeError;
    if (!transient) throw reason;
    let raw: string | null = null;
    try { raw = storage()?.getItem(PREFIX + key) ?? null; } catch { /* Keep the original network error. */ }
    if (raw !== null) {
      try { return parse(JSON.parse(raw)); } catch { forgetCachedRead(key); }
    }
    throw reason;
  }
}
